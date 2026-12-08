# -*- coding: utf-8 -*-
"""
多區刷卡報到 — Streamlit 網頁版

- 一台電腦執行本程式（伺服器），各區報到電腦用瀏覽器開 http://伺服器IP:8501
- 開網頁先選報到區域；網址會帶 ?site=區域，重新整理或加入書籤都不用重選
- 所有紀錄集中寫在伺服器的一個 CSV，寫入時加鎖 → 不同區同時刷同一人也只會記一筆
- 共用邏輯（名單、去重、匯出）沿用 checkin.py
"""
import datetime as dt
import html
import io
import os
import threading

import pandas as pd
import streamlit as st

import checkin as core

INPUT_LABEL = "刷卡或輸入工號"
st.set_page_config(page_title="刷卡報到", page_icon="✅", layout="wide")


# ---------------------------------------------------------------- 伺服器端共用狀態
class WebStore:
    """所有區共用的報到紀錄（記憶體＋CSV），用 lock 確保去重判斷與寫入不會交錯"""

    def __init__(self, path):
        self.path = path
        os.makedirs(os.path.dirname(path), exist_ok=True)
        self.lock = threading.Lock()
        self.records = core.LogStore._read(path)        # 重開程式時從 CSV 還原
        self.first = core.first_checkins(self.records)  # 工號 → 最早一筆
        self.seen = {(r["工號"], r["報到區域"]) for r in self.records}  # 已寫過的 (工號, 區域)

    def _write(self, rec):
        core.LogStore._append(self.path, [rec])  # 先寫檔成功才算數
        self.records.append(rec)
        self.seen.add((rec["工號"], rec["報到區域"]))

    def checkin(self, person, site, raw):
        """回傳 (是否新報到, 該人的最早紀錄)"""
        with self.lock:
            emp = person["工號"]
            rec = {"報到時間": dt.datetime.now().strftime(core.TIME_FMT), "工號": emp,
                   "姓名": person["姓名"], "報到區域": site, "輸入內容": raw, "電腦名稱": "web"}
            if emp in self.first:
                # 已報到：到「別區」再刷才記一筆（匯出時標示跨區重複）；同區重複刷不寫
                if (emp, site) not in self.seen:
                    self._write(rec)
                return False, self.first[emp]
            self._write(rec)
            self.first[emp] = rec
            return True, rec


@st.cache_resource
def server():
    """整個 Streamlit 程式只建立一次，所有瀏覽器共用"""
    cfg = core.load_config()
    # 找不到正式名單（例如 Streamlit Cloud，名單不放 GitHub）→ 用假資料範例進入測試模式
    sample = os.path.join(core.BASE_DIR, "員工名單_範例.xlsx")
    cfg["test_mode"] = not os.path.exists(cfg["roster"]) and os.path.exists(sample)
    roster = core.Roster(sample if cfg["test_mode"] else cfg["roster"])
    store = WebStore(os.path.join(cfg["shared_dir"], "報到紀錄", "網頁版報到紀錄.csv"))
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
  const typing = a && a.tagName === 'INPUT' && a.type === 'password';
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


def handle_scan(raw, site, cfg, roster, store):
    """處理一次刷卡，結果放進 session_state 給畫面顯示"""
    raw = raw.strip()
    if not raw:
        return
    now = dt.datetime.now()
    p = roster.lookup(raw)
    if not p:
        msg, kind, result = f"查無此卡號／工號：{raw}", "err", "查無資料"
    else:
        new, rec = store.checkin(p, site, raw)
        if not new:
            result = f"已於 {rec['報到時間'][5:16]} 在「{rec['報到區域']}」報到"
            msg, kind = f"{p['姓名']}　{result}", "warn"
        elif now >= cfg["cutoff"]:
            msg, kind, result = f"{p['姓名']}　已記錄（已過截止時間，不列入匯出）", "warn", "逾時報到"
        else:
            msg, kind, result = f"{p['姓名']}　報到成功", "ok", "報到成功"
    st.session_state["msg"] = (msg, kind)
    st.session_state["beep"] = ("ok" if kind == "ok" else "ng", now.timestamp())
    st.session_state.setdefault("history", []).insert(0, {
        "時間": now.strftime("%H:%M:%S"), "工號": p["工號"] if p else raw,
        "姓名": p["姓名"] if p else "", "結果": result})
    del st.session_state["history"][30:]


def get_admin_pw(cfg):
    """管理密碼：優先用 Streamlit Secrets（雲端，不在 GitHub），其次 config.ini（VM）"""
    try:
        pw = str(st.secrets.get("admin_password", "")).strip()
    except Exception:  # 沒有 secrets 檔
        pw = ""
    return pw or cfg["admin_pw"]


def upload_roster(cfg):
    """上傳員工名單：先驗證格式，通過才覆蓋正式名單並重新載入"""
    up = st.file_uploader("上傳員工名單 Excel（.xlsx 或 .xls，需有工號、姓名、卡號欄）", type=["xlsx", "xls"])
    if not up or not st.button("套用此名單", type="primary"):
        return
    tmp = os.path.join(os.path.dirname(cfg["roster"]), "_upload_tmp.xlsx")
    with open(tmp, "wb") as f:
        f.write(up.getvalue())
    try:
        n = len(core.Roster(tmp).people)
    except Exception as e:
        os.remove(tmp)
        st.error(f"名單格式有誤，未套用：{e}")
        return
    os.replace(tmp, cfg["roster"])
    server.clear()  # 重建共用狀態，改用新名單；已報到紀錄從 CSV 還原
    st.session_state["admin_msg"] = f"已套用新名單，共 {n} 人"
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
             "舊紀錄會在 VM 另存一份「清除前備份」檔，需要時只能由管理員到 VM 取回。")
    pw2 = st.text_input("請再次輸入管理密碼以確認清除", type="password", key="clear_pw")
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
                os.replace(store.path, store.path.replace(".csv", f"_清除前備份_{dt.datetime.now():%Y%m%d_%H%M%S}.csv"))
            store.records.clear()
            store.first.clear()
            store.seen.clear()
        _close_clear()
        st.session_state["admin_msg"] = "報到紀錄已清除（舊紀錄已另存備份檔）"
        st.rerun()


def admin_panel(cfg, roster, store):
    with st.expander("管理：匯出報到名單 / 上傳名單 / 清除紀錄"):
        pw = get_admin_pw(cfg)
        if not pw:
            st.warning("尚未設定管理密碼，管理功能已鎖定。\n\n"
                       "Streamlit Cloud：Manage app → Settings → Secrets 填入 `admin_password = \"你的密碼\"`\n\n"
                       "VM：在 config.ini 的「管理密碼」填入密碼")
            return
        if st.text_input("管理密碼", type="password") != pw:
            st.caption("輸入管理密碼後才可使用")
            return
        if "admin_msg" in st.session_state:
            st.success(st.session_state.pop("admin_msg"))
        wb, n = core.build_workbook(store.records, roster, cfg["cutoff"], cfg["sites"])
        buf = io.BytesIO()
        wb.save(buf)
        st.download_button(f"下載報到名單 Excel（截止 {cfg['cutoff']:%m/%d %H:%M} 前，共 {n} 人）",
                           buf.getvalue(), f"報到名單_{dt.datetime.now():%Y%m%d_%H%M}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.caption(f"目前名單 {len(roster.people)} 人" + ("（測試用範例名單）" if cfg["test_mode"] else ""))
        if roster.warnings:
            st.warning("名單提醒：\n\n" + "\n\n".join(roster.warnings))
        st.markdown("---")
        upload_roster(cfg)
        if st.button("重新載入員工名單（直接替換 VM 上的名單檔後按）"):
            server.clear()
            st.rerun()
        clear_records(store, pw)


# ---------------------------------------------------------------- 主程式
def main():
    try:
        cfg, roster, store = server()
    except Exception as e:  # 設定檔或名單有問題
        st.error(f"啟動失敗：{e}")
        st.stop()
    style()
    if cfg["test_mode"]:
        st.warning("測試模式：找不到正式員工名單，目前使用「員工名單_範例.xlsx」假資料"
                   "（卡號 0012345678～0012345681 或工號 A0001～A0004）。"
                   "可在頁面下方「管理」上傳正式名單；雲端環境重啟後名單與報到紀錄都會清空，需重新上傳。")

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

    with st.form("scan", clear_on_submit=True, border=False):
        raw = st.text_input(INPUT_LABEL, label_visibility="collapsed", placeholder="請刷卡")
        if st.form_submit_button("送出"):
            handle_scan(raw, site, cfg, roster, store)

    msg, kind = st.session_state.get("msg", ("請刷卡", "idle"))
    st.markdown(f'<div class="result {kind}">{html.escape(msg)}</div>', unsafe_allow_html=True)

    # 統計只算截止前的報到
    valid = [r for r in store.first.values() if core.parse_time(r["報到時間"]) < cfg["cutoff"]]
    c1, c2, c3 = st.columns(3)
    c1.metric(f"{site} 已報到", sum(1 for r in valid if r["報到區域"] == site))
    c2.metric("全區已報到", len(valid))
    c3.metric("名單人數", len(roster.people))

    st.markdown("##### 本台最近刷卡")
    hist = st.session_state.get("history", [])
    if hist:
        st.dataframe(pd.DataFrame(hist), hide_index=True, width="stretch")
    else:
        st.caption("尚無紀錄")

    admin_panel(cfg, roster, store)
    keep_focus_and_beep()


main()
