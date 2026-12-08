# -*- coding: utf-8 -*-
"""
多區刷卡報到 — Streamlit 網頁版

- 一台電腦執行本程式（伺服器），各區報到電腦用瀏覽器開 http://伺服器IP:8501
- 開網頁先選報到區域；網址會帶 ?site=區域，重新整理或加入書籤都不用重選
- 所有紀錄集中寫在伺服器的一個 CSV，寫入時加鎖 → 不同區同時刷同一人也只會記一筆
- 共用邏輯（名單、去重、匯出）沿用 checkin.py
- 雲端存檔：Secrets 設了 github_token、data_repo 時，報到紀錄與名單自動存到私人 GitHub repo，
  Streamlit Cloud 休眠／重啟後自動取回（沒設定就只存在本機，適用 VM）
"""
import base64
import datetime as dt
import html
import io
import os
import threading
import time
import urllib.parse

import requests

import pandas as pd
import streamlit as st

import checkin as core

INPUT_LABEL = "刷卡或輸入工號"
APP_VERSION = "1208-7"  # 用來確認雲端已更新到哪一版
st.set_page_config(page_title="刷卡報到", page_icon="✅", layout="wide")


# ---------------------------------------------------------------- 雲端存檔（私人 GitHub repo）
class RemoteStore:
    """報到紀錄、員工名單存到私人 GitHub repo；本機檔為主，背景每 15 秒把有變動的紀錄上傳"""
    RECORDS, ROSTER = "報到紀錄.csv", "員工名單.xlsx"  # repo 內檔名（舊版本都留在 repo 歷史）
    INTERVAL = 15

    def __init__(self, token, repo):
        self.repo = repo
        self.h = {"Authorization": f"Bearer {token}", "X-GitHub-Api-Version": "2022-11-28"}
        self.sha = {}            # repo 內檔名 → 目前版本 sha（更新檔案時要帶）
        self.lock = threading.Lock()
        self.pending = None      # (本機檔, 讀檔用的 lock)：有待上傳的報到紀錄
        self.ok, self.status = True, "尚無變動"

    def _url(self, path):
        return f"https://api.github.com/repos/{self.repo}/contents/{urllib.parse.quote(path)}"

    def check_access(self):
        """金鑰看不到私人 repo 時 GitHub 回 404（不是 401），不先檢查會被誤當成「repo 裡沒有檔案」"""
        r = requests.get(f"https://api.github.com/repos/{self.repo}", headers=self.h, timeout=30)
        if r.status_code in (401, 403, 404):
            raise RuntimeError(
                f"GitHub 金鑰無法存取私人 repo「{self.repo}」（HTTP {r.status_code}）。"
                "請到 GitHub → Settings → Developer settings → Fine-grained tokens 編輯這把金鑰："
                "Repository access 要選到 checkin-data，Permissions 的 Contents 要設 Read and write；"
                "或確認金鑰沒有過期、Secrets 裡的金鑰完整貼上。")
        r.raise_for_status()

    def download(self, path, local):
        """repo 有此檔就下載覆蓋本機；回傳是否有檔案"""
        r = requests.get(self._url(path), headers={**self.h, "Accept": "application/vnd.github.object"}, timeout=30)
        if r.status_code == 404:
            return False
        r.raise_for_status()
        self.sha[path] = r.json()["sha"]
        raw = requests.get(self._url(path), headers={**self.h, "Accept": "application/vnd.github.raw"}, timeout=120)
        raw.raise_for_status()
        os.makedirs(os.path.dirname(local), exist_ok=True)
        with open(local, "wb") as f:
            f.write(raw.content)
        return True

    def upload(self, path, data, msg):
        for attempt in range(2):
            body = {"message": msg, "content": base64.b64encode(data).decode()}
            if path in self.sha:
                body["sha"] = self.sha[path]
            r = requests.put(self._url(path), headers=self.h, json=body, timeout=120)
            if r.status_code in (409, 422) and attempt == 0:  # 版本對不上 → 重抓 sha 再試一次（以本機為準）
                g = requests.get(self._url(path), headers=self.h, timeout=30)
                if g.ok:
                    self.sha[path] = g.json()["sha"]
                else:
                    self.sha.pop(path, None)
                continue
            r.raise_for_status()
            self.sha[path] = r.json()["content"]["sha"]
            return

    def mark(self, local, file_lock):
        self.pending = (local, file_lock)

    def flush(self):
        """把有變動的報到紀錄上傳；失敗就留著下次重試"""
        with self.lock:
            job, self.pending = self.pending, None
            if not job:
                return
            try:
                with job[1]:  # 讀檔時不讓別人同時寫入
                    with open(job[0], "rb") as f:
                        data = f.read()
                self.upload(self.RECORDS, data, f"報到紀錄 {core.tw_now():%m/%d %H:%M:%S}")
                self.ok, self.status = True, f"已存檔 {core.tw_now():%m/%d %H:%M:%S}"
            except Exception as e:
                self.pending = self.pending or job
                self.ok, self.status = False, f"存檔失敗，稍後自動重試（{e}）"

    def loop(self):
        while True:
            time.sleep(self.INTERVAL)
            self.flush()


def secret(key):
    """讀 Streamlit Secrets（雲端設定，不在 GitHub）；沒有就回空字串"""
    try:
        return str(st.secrets.get(key, "")).strip()
    except Exception:  # 沒有 secrets 檔
        return ""


def why_no_roster():
    """測試模式時說明為何沒讀到正式名單，方便排查 Secrets 設定"""
    token, repo = remote_conn()
    missing = [k for k, v in (("github_token", token), ("data_repo", repo)) if not v]
    if missing:
        return "Streamlit Secrets 沒有讀到 " + "、".join(missing)
    return f"已連到私人 repo「{repo}」，但裡面沒有員工名單.xlsx"


def records_path(cfg):
    return os.path.join(cfg["shared_dir"], "報到紀錄", "網頁版報到紀錄.csv")


def remote_conn():
    """雲端存檔設定；改 Secrets 時 Streamlit 不會重啟程式，用它當快取鍵，設定一變就重新建立"""
    return secret("github_token"), secret("data_repo")


def remote():
    token, repo = remote_conn()
    return _remote(token, repo) if token and repo else None


@st.cache_resource
def _remote(token, repo):
    """同一組設定只建立一次：從 repo 取回紀錄與名單，並啟動背景存檔。下載失敗就讓程式啟動失敗，
    避免以空白紀錄開始、之後把雲端舊資料蓋掉"""
    cfg = core.load_config()
    rs = RemoteStore(token, repo)
    rs.check_access()
    rs.download(rs.RECORDS, records_path(cfg))
    rs.download(rs.ROSTER, cfg["roster"])
    threading.Thread(target=rs.loop, daemon=True).start()
    return rs


# ---------------------------------------------------------------- 伺服器端共用狀態
class WebStore:
    """所有區共用的報到紀錄（記憶體＋CSV），用 lock 確保去重判斷與寫入不會交錯"""

    def __init__(self, path, rs=None):
        self.path = path
        self.rs = rs  # 雲端存檔（可為 None）
        os.makedirs(os.path.dirname(path), exist_ok=True)
        self.lock = threading.Lock()
        self.records = core.LogStore._read(path)        # 重開程式時從 CSV 還原
        self.first = core.first_checkins(self.records)  # 工號 → 最早一筆
        self.seen = {(r["工號"], r["報到區域"]) for r in self.records}  # 已寫過的 (工號, 區域)
        self.epoch = 0  # 每清除一次 +1，各瀏覽器據此清空結果訊息

    def _write(self, rec):
        core.LogStore._append(self.path, [rec])  # 先寫檔成功才算數
        self.records.append(rec)
        self.seen.add((rec["工號"], rec["報到區域"]))
        self.sync()

    def sync(self):
        if self.rs:
            self.rs.mark(self.path, self.lock)

    def checkin(self, person, site, raw):
        """回傳 (是否新報到, 該人的最早紀錄)"""
        with self.lock:
            emp = person["工號"]
            rec = {"報到時間": core.tw_now().strftime(core.TIME_FMT), "工號": emp,
                   "姓名": person["姓名"], "報到區域": site, "輸入內容": raw, "電腦名稱": "web"}
            if emp in self.first:
                # 已報到：到「別區」再刷才記一筆（匯出時標示跨區重複）；同區重複刷不寫
                if (emp, site) not in self.seen:
                    self._write(rec)
                return False, self.first[emp]
            self._write(rec)
            self.first[emp] = rec
            return True, rec


# ---------------------------------------------------------------- 各區最近刷卡（存在伺服器，依區域分開）
HIST_MAX = 30
HIST_FMT = "%m/%d %H:%M:%S"


def _hist(store):
    """區域 → 最近刷卡清單（新的在前）。存在伺服器端，瀏覽器重新整理或報到電腦隔天重開機都還在；
    伺服器重啟時從報到紀錄 CSV 重建（只還原有寫進紀錄的報到，查無資料等錯誤不會還原）。
    用模組函式而非 WebStore 方法：雲端更新程式時快取裡可能還是舊版物件"""
    h = getattr(store, "hist", None)
    if h is None:
        h = {}
        for r in sorted(store.records, key=lambda r: core.parse_time(r["報到時間"])):
            first = store.first.get(r["工號"])
            if first is None or first is r:
                result = "報到成功"
            else:
                result = f"已於 {first['報到時間'][5:16]} 在「{first['報到區域']}」報到"
            h.setdefault(r["報到區域"], []).insert(0, {
                "時間": core.parse_time(r["報到時間"]).strftime(HIST_FMT),
                "工號": r["工號"], "姓名": r["姓名"], "結果": result})
        for rows in h.values():
            del rows[HIST_MAX:]
        store.hist = h
    return h


def recent_rows(store, site):
    with store.lock:
        return list(_hist(store).get(site, []))


def add_recent(store, site, row):
    with store.lock:
        rows = _hist(store).setdefault(site, [])
        rows.insert(0, row)
        del rows[HIST_MAX:]


@st.cache_resource
def server(conn):
    """所有瀏覽器共用；conn（雲端存檔設定）改變時重新建立"""
    rs = remote()  # 先從雲端取回紀錄與名單
    cfg = core.load_config()
    # 找不到正式名單（例如 Streamlit Cloud，名單不放 GitHub）→ 用假資料範例進入測試模式
    sample = os.path.join(core.BASE_DIR, "員工名單_範例.xlsx")
    cfg["test_mode"] = not os.path.exists(cfg["roster"]) and os.path.exists(sample)
    roster = core.Roster(sample if cfg["test_mode"] else cfg["roster"])
    store = WebStore(records_path(cfg), rs)
    return cfg, roster, store


# ---------------------------------------------------------------- 畫面元件
def style():
    st.markdown("""<style>
.block-container { padding-top: 4rem; }  /* 留出 Streamlit 上方固定工具列的高度，避免按鈕被蓋住 */
.result { font-size: 2.6rem; font-weight: 700; text-align: center; padding: 1.2rem;
          border-radius: 12px; margin: .6rem 0 1rem; }
.ok   { background:#E2F5E9; color:#00803A; }
.warn { background:#FFF1E0; color:#B45309; }
.err  { background:#FDE7E7; color:#C00000; }
.idle { background:#F0F2F6; color:#666; }
div[data-testid="stTextInput"] input { font-size: 2rem; text-align: center; height: 3.4rem; }
</style>""", unsafe_allow_html=True)


def keep_focus_and_beep():
    """瀏覽器端：游標隨時拉回輸入框（刷卡前不用點滑鼠）、依結果播放提示音"""
    b = st.session_state.pop("beep", None)
    sound = ""
    if b:
        f1, f2 = (880, 1320) if b[0] == "ok" else (300, 220)
        # 註解帶時間戳，確保每次內容不同 → iframe 會重新執行
        sound = f"""
try {{
  const C = new (window.AudioContext || window.webkitAudioContext)();
  [[{f1},0],[{f2},0.12]].forEach(([f,t]) => {{
    const o = C.createOscillator(), g = C.createGain();
    o.frequency.value = f; o.connect(g); g.connect(C.destination);
    g.gain.setValueAtTime(0.2, C.currentTime + t);
    o.start(C.currentTime + t); o.stop(C.currentTime + t + 0.11);
  }});
}} catch (e) {{}}  // {b[1]}"""
    st.iframe(f"""
<script>
const doc = window.parent.document;
function focusScan() {{
  const inp = doc.querySelector('input[aria-label="{INPUT_LABEL}"]');
  const a = doc.activeElement;
  const typing = a && a !== inp && (a.tagName === 'INPUT' || a.tagName === 'TEXTAREA');  // 正在別的框打字
  const dialog = doc.querySelector('[role="dialog"]');  // 跳出視窗開著時不要搶游標
  if (inp && a !== inp && !typing && !dialog) inp.focus();
}}
focusScan();
if (!window.__scanTimer) window.__scanTimer = setInterval(focusScan, 600);
{sound}
</script>""", height=1)


def pick_site(cfg):
    st.title(cfg["title"])
    st.subheader("請選擇本台電腦的報到區域")
    cols = st.columns(len(cfg["sites"]))
    for c, s in zip(cols, cfg["sites"]):
        if c.button(s, width="stretch", type="primary"):
            st.query_params["site"] = s
            st.rerun()


def show_result(store, site, msg, kind, result, emp, name):
    """結果放進 session_state 給畫面顯示、播提示音；加進伺服器端「本區最近刷卡」"""
    now = core.tw_now()
    st.session_state["msg"] = (msg, kind)
    st.session_state["beep"] = ("ok" if kind == "ok" else "ng", now.timestamp())
    add_recent(store, site, {"時間": now.strftime(HIST_FMT), "工號": emp, "姓名": name, "結果": result})


def closed(cfg):
    return core.tw_now() >= cfg["cutoff"]


def do_checkin(p, site, raw, cfg, store):
    """報到一人（名單內或新人）；截止後一律不收"""
    if closed(cfg):
        return show_result(store, site, f"報到已於 {cfg['cutoff']:%m/%d %H:%M} 截止", "err", "已截止", p["工號"], p["姓名"])
    new, rec = store.checkin(p, site, raw)
    who = p["姓名"] or f"工號 {p['工號']}"  # 新人手動登記沒有姓名
    if new:
        show_result(store, site, f"{who}　報到成功", "ok", "報到成功", p["工號"], p["姓名"])
    else:
        result = f"已於 {rec['報到時間'][5:16]} 在「{rec['報到區域']}」報到"
        show_result(store, site, f"{who}　{result}", "warn", result, p["工號"], p["姓名"])


def handle_scan(raw, site, cfg, roster, store):
    """處理一次刷卡"""
    raw = raw.strip()
    if not raw:
        return
    p = roster.lookup(raw)
    if not p:
        return show_result(store, site, f"查無此卡號／工號：{raw}（新人請用下方「手動登記」）", "err", "查無資料", raw, "")
    do_checkin(p, site, raw, cfg, store)


def manual_entry(site, cfg, roster, store):
    """名單上沒有的人（例如新人）：只輸入工號直接報到；工號若其實在名單內，就照名單報到"""
    with st.expander("新人（名單上沒有）手動登記"):
        with st.form("manual", clear_on_submit=True, border=False):
            c1, c2 = st.columns([3, 1], vertical_alignment="bottom")
            emp = core.norm_id(c1.text_input("新人工號"))
            if c2.form_submit_button("登記報到", width="stretch"):
                if not emp:
                    st.error("請輸入工號")
                    return
                p = roster.by_id.get(emp) or {"工號": emp, "姓名": ""}  # 已在名單內就以名單為準
                do_checkin(p, site, "手動登記", cfg, store)
                st.rerun()


def get_admin_pw(cfg):
    """管理員密碼（清除紀錄、替換名單用）：優先用 Streamlit Secrets（雲端，不在 GitHub），其次 config.ini（VM）"""
    return secret("admin_password") or cfg["admin_pw"]


def get_view_pw(cfg):
    """進入管理頁面＋下載 Excel 的密碼（給各區同仁）；沒設定就只能用管理員密碼"""
    return secret("download_password") or get_admin_pw(cfg)


def stamp():
    return f"{core.tw_now():%Y%m%d_%H%M%S}"


def upload_roster(cfg, roster, pw):
    """上傳員工名單：先驗證格式 → 跳出提醒視窗 → 再次輸入密碼才替換（舊名單另存備份）"""
    up = st.file_uploader("上傳員工名單 Excel（.xlsx 或 .xls，需有工號、姓名、卡號欄）", type=["xlsx", "xls"])
    if up and st.button("套用此名單", type="primary"):
        tmp = os.path.join(os.path.dirname(cfg["roster"]), f"_upload_tmp_{stamp()}.xlsx")
        with open(tmp, "wb") as f:
            f.write(up.getvalue())
        try:
            n = len(core.Roster(tmp).people)
        except Exception as e:
            os.remove(tmp)
            st.error(f"名單格式有誤，未套用：{e}")
            return
        st.session_state["upload"] = {"tmp": tmp, "n": n, "name": up.name}
    if "upload" in st.session_state:
        confirm_upload(cfg, roster, pw)


def _close_upload():
    u = st.session_state.pop("upload", None)
    st.session_state.pop("upload_pw", None)
    if u and os.path.exists(u["tmp"]):
        os.remove(u["tmp"])  # 取消時刪掉暫存檔


@st.dialog("⚠ 確認替換員工名單", on_dismiss=_close_upload)
def confirm_upload(cfg, roster, pw):
    u = st.session_state["upload"]
    st.warning(f"將用「{u['name']}」（{u['n']} 人）取代目前名單（{len(roster.people)} 人）。\n\n"
               "已報到紀錄不受影響；但不在新名單內的人，之後刷卡會顯示查無資料。\n\n"
               "目前的名單會在伺服器另存一份「替換前備份」。")
    pw2 = st.text_input("請輸入管理員密碼（清除／替換用）以確認替換", type="password", key="upload_pw")
    c1, c2 = st.columns(2)
    if c2.button("取消", width="stretch"):
        _close_upload()
        st.rerun()
    if c1.button("確定替換", type="primary", width="stretch"):
        if pw2 != pw:
            st.error("密碼錯誤，名單未替換")
            return
        if os.path.exists(cfg["roster"]):
            base, ext = os.path.splitext(cfg["roster"])
            os.replace(cfg["roster"], f"{base}_替換前備份_{stamp()}{ext}")
        os.replace(u["tmp"], cfg["roster"])
        rs = remote()
        if rs:
            try:
                with open(cfg["roster"], "rb") as f:
                    rs.upload(rs.ROSTER, f.read(), f"替換員工名單（{u['n']} 人）")
            except Exception as e:
                st.session_state["admin_err"] = f"名單已套用，但雲端存檔失敗，重啟後會還原成舊名單：{e}"
        st.session_state.pop("upload", None)
        st.session_state.pop("upload_pw", None)
        server.clear()  # 重建共用狀態，改用新名單；已報到紀錄從 CSV 還原
        st.session_state["admin_msg"] = f"已套用新名單，共 {u['n']} 人（舊名單已另存備份）"
        st.rerun()


def clear_records(store, pw):
    """清除報到紀錄（測試結束、正式開始前用）：按鈕 → 跳出提醒視窗 → 再次輸入密碼才清除"""
    st.markdown("---")
    if st.button("清除報到紀錄（測試結束、正式開始前使用）"):
        st.session_state["clear_open"] = True
    if st.session_state.get("clear_open"):
        confirm_clear(store, pw)


def _close_clear():
    st.session_state.pop("clear_open", None)
    st.session_state.pop("clear_pw", None)  # 不保留已輸入的密碼


@st.dialog("⚠ 確認清除所有報到紀錄", on_dismiss=_close_clear)  # 按右上角 X 關閉也會清掉狀態
def confirm_clear(store, pw):
    st.error(f"清除後，所有區域的報到紀錄都會消失（目前 {len(store.first)} 人、{len(store.records)} 筆），"
             "畫面統計和匯出的 Excel 都會從 0 開始，網頁上無法復原。\n\n"
             "舊紀錄會另存一份「清除前備份」，雲端存檔的歷史版本也會保留，需要時由管理員取回。")
    pw2 = st.text_input("請輸入管理員密碼（清除／替換用）以確認清除", type="password", key="clear_pw")
    c1, c2 = st.columns(2)
    if c2.button("取消", width="stretch"):
        _close_clear()
        st.rerun()
    if c1.button("確定清除", type="primary", width="stretch"):
        if pw2 != pw:
            st.error("密碼錯誤，未清除任何紀錄")
            return
        with store.lock:
            if os.path.exists(store.path):
                os.replace(store.path, store.path.replace(".csv", f"_清除前備份_{stamp()}.csv"))
            core.LogStore._append(store.path, [])  # 只有表頭的新檔
            store.records.clear()
            store.first.clear()
            store.seen.clear()
            store.hist = {}  # 各區最近刷卡也清空
            store.epoch = getattr(store, "epoch", 0) + 1
        store.sync()
        _close_clear()
        st.session_state["admin_msg"] = "報到紀錄已清除（舊紀錄已另存備份檔）"
        st.rerun()


def admin_panel(cfg, roster, store):
    with st.expander("管理：匯出報到名單 / 上傳名單 / 清除紀錄"):
        pw = get_admin_pw(cfg)  # 清除、替換用
        if not pw:
            st.warning("尚未設定管理密碼，管理功能已鎖定。\n\n"
                       "Streamlit Cloud：Manage app → Settings → Secrets 填入 `admin_password = \"你的密碼\"`\n\n"
                       "VM：在 config.ini 的「管理密碼」填入密碼")
            return
        if st.text_input("管理密碼", type="password") not in (get_view_pw(cfg), pw):
            st.caption("輸入管理密碼後才可使用")
            return
        if "admin_msg" in st.session_state:
            st.success(st.session_state.pop("admin_msg"))
        if "admin_err" in st.session_state:
            st.error(st.session_state.pop("admin_err"))
        rs = remote()
        st.caption(f"雲端存檔（{rs.repo}）：{rs.status}" if rs else
                   "未設定雲端存檔：資料只存在本機，Streamlit Cloud 休眠或重啟後會清空")
        wb, n = core.build_workbook(store.records, roster, cfg["cutoff"], cfg["sites"])
        buf = io.BytesIO()
        wb.save(buf)
        st.download_button(f"下載報到名單 Excel（截止 {cfg['cutoff']:%m/%d %H:%M} 前，共 {n} 人）",
                           buf.getvalue(), f"報到名單_{core.tw_now():%Y%m%d_%H%M}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.caption(f"目前名單 {len(roster.people)} 人" + ("（測試用範例名單）" if cfg["test_mode"] else ""))
        if roster.warnings:
            st.warning("名單提醒：\n\n" + "\n\n".join(roster.warnings))
        st.markdown("---")
        upload_roster(cfg, roster, pw)
        if st.button("重新載入員工名單（直接替換 VM 上的名單檔後按）"):
            server.clear()
            st.rerun()
        clear_records(store, pw)


# ---------------------------------------------------------------- 主程式
def main():
    try:
        cfg, roster, store = server(remote_conn())
    except Exception as e:  # 設定檔或名單有問題
        st.error(f"啟動失敗：{e}")
        st.stop()
    style()
    if cfg["test_mode"]:
        st.warning("測試模式：找不到正式員工名單，目前使用「員工名單_範例.xlsx」假資料"
                   "（卡號 0012345678～0012345681 或工號 A0001～A0004）。"
                   "可在頁面下方「管理」上傳正式名單。\n\n"
                   f"原因：{why_no_roster()}　（程式版本 {APP_VERSION}）")
    rs = remote()
    if rs and not rs.ok:
        st.error("雲端存檔暫時失敗，系統會自動重試；報到可照常進行。若持續出現請通知管理員。")

    epoch = getattr(store, "epoch", 0)  # 雲端更新程式時，快取裡可能還是舊版物件
    if st.session_state.get("epoch") != epoch:  # 紀錄被清除過 → 本台結果訊息也清空
        st.session_state["epoch"] = epoch
        st.session_state.pop("msg", None)

    site = st.query_params.get("site")
    if site not in cfg["sites"]:
        pick_site(cfg)
        return

    head, switch = st.columns([5, 1], vertical_alignment="center")
    head.markdown(f"## {cfg['title']}　｜　報到區域：**{site}**")
    if switch.button("切換區域", width="stretch"):
        del st.query_params["site"]
        st.session_state.pop("msg", None)
        st.rerun()
    st.caption(f"截止時間：{cfg['cutoff']:%Y/%m/%d %H:%M}　刷卡或輸入工號後按 Enter")

    if closed(cfg):  # 截止後全區鎖定，不再收刷卡
        st.markdown(f'<div class="result err">報到已於 {cfg["cutoff"]:%m/%d %H:%M} 截止</div>',
                    unsafe_allow_html=True)
    else:
        with st.form("scan", clear_on_submit=True, border=False):
            raw = st.text_input(INPUT_LABEL, label_visibility="collapsed", placeholder="請刷卡")
            if st.form_submit_button("送出"):
                handle_scan(raw, site, cfg, roster, store)
        msg, kind = st.session_state.get("msg", ("請刷卡", "idle"))
        st.markdown(f'<div class="result {kind}">{html.escape(msg)}</div>', unsafe_allow_html=True)
        manual_entry(site, cfg, roster, store)

    # 統計只算截止前的報到
    valid = [r for r in store.first.values() if core.parse_time(r["報到時間"]) < cfg["cutoff"]]
    c1, c2, c3 = st.columns(3)
    c1.metric(f"{site} 已報到", sum(1 for r in valid if r["報到區域"] == site))
    c2.metric("全區已報到", len(valid))
    c3.metric("名單人數", len(roster.people))

    st.markdown(f"##### {site} 最近刷卡")
    hist = recent_rows(store, site)
    if hist:
        st.dataframe(pd.DataFrame(hist), hide_index=True, width="stretch")
    else:
        st.caption("尚無紀錄")

    admin_panel(cfg, roster, store)
    keep_focus_and_beep()


main()
