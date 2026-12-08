# -*- coding: utf-8 -*-
"""
多區連線刷卡報到程式

運作方式
- 各區報到電腦都指向同一個「共用資料夾」（公司檔案伺服器或 OneDrive / SharePoint 同步資料夾）
- 每台電腦只寫自己的紀錄檔：共用資料夾/報到紀錄/<區域>_<電腦名稱>.csv
  → 多台電腦同時寫入也不會互相覆蓋或鎖檔
- 刷卡時讀取所有區的紀錄判斷是否已報到；已報到就不再寫入
- 網路斷線時先寫在本機「待同步」檔，連線恢復後自動補寫回共用資料夾
- 匯出時合併所有紀錄，同一工號只取最早的一筆，且只算截止時間之前的報到
"""
import configparser
import csv
import datetime as dt
import glob
import os
import socket
import sys
try:  # 只有桌面版需要 tkinter；Streamlit Cloud 等沒有圖形介面的 Linux 環境沒有它
    import tkinter as tk
    from tkinter import messagebox, ttk
except ImportError:
    tk = messagebox = ttk = None

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.ini")
LOG_FIELDS = ["報到時間", "工號", "姓名", "報到區域", "輸入內容", "電腦名稱"]
TIME_FMT = "%Y-%m-%d %H:%M:%S"
TW = dt.timezone(dt.timedelta(hours=8))  # 台灣時間（雲端主機多為 UTC，不能用主機時間）
MANUAL_PREFIX = "新人-"                  # 無工號新人手動登記時的代號開頭
REFRESH_MS = 15000  # 每 15 秒更新統計並嘗試補同步


# ---------------------------------------------------------------- 共用工具
def norm_card(v):
    """卡號正規化：去空白、去 Excel 的 .0、去開頭 0（讀卡機常會補 0）"""
    s = str(v if v is not None else "").strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s.lstrip("0")


def norm_id(v):
    """工號正規化：去空白、轉大寫、去 Excel 的 .0"""
    s = str(v if v is not None else "").strip().upper()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def tw_now():
    """目前台灣時間（不帶時區，與紀錄格式一致）"""
    return dt.datetime.now(TW).replace(tzinfo=None)


def parse_time(s):
    try:
        return dt.datetime.strptime(s, TIME_FMT)
    except (TypeError, ValueError):
        return None


def resolve(path):
    """config 裡的相對路徑以程式所在資料夾為準"""
    path = os.path.expandvars(os.path.expanduser(path.strip()))
    return path if os.path.isabs(path) else os.path.join(BASE_DIR, path)


def load_config():
    cp = configparser.ConfigParser()
    if not cp.read(CONFIG_PATH, encoding="utf-8"):
        raise FileNotFoundError(f"找不到設定檔：{CONFIG_PATH}")
    s = cp["設定"]
    return {
        "shared_dir": resolve(s.get("共用資料夾")),
        "roster": resolve(s.get("員工名單")),
        "local_dir": resolve(s.get("本機資料夾", "本機資料")),
        "cutoff": dt.datetime.strptime(s.get("截止時間").strip(), "%Y-%m-%d %H:%M"),
        "sites": [x.strip() for x in s.get("報到區域").split(",") if x.strip()],
        "title": s.get("活動名稱", "報到").strip(),
        "admin_pw": s.get("管理密碼", "").strip(),
    }


# ---------------------------------------------------------------- 員工名單
class Roster:
    """員工名單：Excel(.xlsx) 或 CSV，需有「工號」「姓名」欄，「卡號」欄選填"""

    def __init__(self, path):
        self.people = []      # [{"工號","姓名","卡號"}]
        self.by_id = {}
        self.by_card = {}
        self.warnings = []
        rows = self._read_rows(path)
        hdr_idx, cols = self._find_header(rows)
        self.cols = cols  # {欄名: 欄索引}，匯出新人列時用來放工號、姓名
        self.header = [str(c or "").strip() for c in rows[hdr_idx]]  # 原名單表頭（匯出時照原樣輸出）
        for r_no, row in enumerate(rows[hdr_idx + 1:], start=hdr_idx + 2):
            get = lambda key: row[cols[key]] if cols.get(key) is not None and cols[key] < len(row) else ""
            emp = norm_id(get("工號"))
            if not emp:
                continue
            p = {"工號": emp, "姓名": str(get("姓名") or "").strip(), "卡號": norm_card(get("卡號")),
                 "_row": [self._cell(c) for c in row[:len(self.header)]]}  # 原名單整列
            if emp in self.by_id:
                self.warnings.append(f"第 {r_no} 列工號 {emp} 重複，只取第一筆")
                continue
            self.people.append(p)
            self.by_id[emp] = p
            if p["卡號"]:
                if p["卡號"] in self.by_card:
                    self.warnings.append(f"第 {r_no} 列卡號 {p['卡號']} 與 {self.by_card[p['卡號']]['工號']} 重複")
                else:
                    self.by_card[p["卡號"]] = p

    @staticmethod
    def _cell(v):
        """原名單儲存格照原樣輸出；舊版 .xls 的整數會讀成 1234.0，轉回 1234"""
        return int(v) if isinstance(v, float) and v.is_integer() else v

    @staticmethod
    def _sheets(path):
        """依檔案內容（不看副檔名）讀出每個工作表的資料列：.xlsx / 舊版 .xls / CSV"""
        with open(path, "rb") as f:
            sig = f.read(8)
        if sig.startswith(b"\xd0\xcf\x11\xe0"):  # 舊版 Excel 97-2003（.xls）
            import xlrd  # 只有讀 .xls 才需要
            wb = xlrd.open_workbook(path)
            try:
                return [[sh.row_values(r) for r in range(sh.nrows)] for sh in wb.sheets()]
            finally:
                wb.release_resources()
        if sig.startswith(b"PK"):  # .xlsx
            wb = load_workbook(path, read_only=True, data_only=True)
            try:
                return [[list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets]
            finally:
                wb.close()  # read_only 模式會一直開著檔案，不關的話 Windows 上無法覆蓋名單
        for enc in ("utf-8-sig", "cp950"):  # 其他視為 CSV
            try:
                with open(path, newline="", encoding=enc) as f:
                    return [list(csv.reader(f))]
            except UnicodeDecodeError:
                continue
        raise ValueError("檔案格式無法辨識（請用 .xlsx、.xls 或 CSV）")

    @staticmethod
    def _read_rows(path):
        if not os.path.exists(path):
            raise FileNotFoundError(f"找不到員工名單：{path}")
        # 找第一個含「工號」「姓名」表頭的工作表
        for rows in Roster._sheets(path):
            try:
                Roster._find_header(rows)
                return rows
            except ValueError:
                continue
        raise ValueError("名單中找不到「工號」與「姓名」欄的表頭")

    # 表頭可接受的名稱（依序比對，表頭「包含」任一個即可，英文不分大小寫）
    HEADER_ALIASES = {
        "工號": ["工號", "員工編號", "employee id", "emp id", "empno"],
        "姓名": ["姓名", "名字", "報名員工", "員工帳號", "registered by", "name"],
        "卡號": ["卡號", "card"],
    }

    @staticmethod
    def _find_header(rows):
        """前 10 列內找表頭，回傳 (列索引, {欄名: 欄索引})"""
        for i, row in enumerate(rows[:10]):
            hdr = [str(c or "").strip().lower() for c in row]

            def find(key):
                for alias in Roster.HEADER_ALIASES[key]:
                    for j, h in enumerate(hdr):
                        if alias in h:
                            return j
                return None

            cols = {k: find(k) for k in Roster.HEADER_ALIASES}
            if cols["工號"] is not None and cols["姓名"] is not None and cols["工號"] != cols["姓名"]:
                return i, cols
        raise ValueError("名單前 10 列找不到「工號」與「姓名」欄的表頭")

    def lookup(self, raw):
        """先比卡號，再比工號（工號也容許開頭 0 的差異）"""
        card = norm_card(raw)
        if card and card in self.by_card:
            return self.by_card[card]
        emp = norm_id(raw)
        if emp in self.by_id:
            return self.by_id[emp]
        for p in self.people:
            if p["工號"].lstrip("0") == emp.lstrip("0") and emp.lstrip("0"):
                return p
        return None


# ---------------------------------------------------------------- 報到紀錄
class LogStore:
    def __init__(self, shared_dir, local_dir, site):
        host = socket.gethostname()
        self.site = site
        self.host = host
        self.logs_dir = os.path.join(shared_dir, "報到紀錄")
        self.my_file = os.path.join(self.logs_dir, f"{site}_{host}.csv")
        os.makedirs(local_dir, exist_ok=True)
        self.backup_file = os.path.join(local_dir, f"本機備份_{site}_{host}.csv")
        self.pending_file = os.path.join(local_dir, f"待同步_{site}_{host}.csv")
        self.online = False
        self._cache = {}  # 路徑 -> (mtime, size, rows)，沒變動的檔案不重讀

    @staticmethod
    def _read(path):
        try:
            with open(path, newline="", encoding="utf-8-sig") as f:
                # 其他電腦正在寫入時最後一行可能不完整，缺欄位的就略過
                return [r for r in csv.DictReader(f) if r.get("工號") and parse_time(r.get("報到時間"))]
        except FileNotFoundError:
            return []

    @staticmethod
    def _append(path, rows):
        new = not os.path.exists(path)
        with open(path, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=LOG_FIELDS)
            if new:
                w.writeheader()
            w.writerows(rows)

    def _read_shared(self):
        """讀共用資料夾所有區的紀錄；連不到就用上次讀到的快取"""
        try:
            os.makedirs(self.logs_dir, exist_ok=True)
            paths = glob.glob(os.path.join(self.logs_dir, "*.csv"))
            rows = []
            for p in paths:
                st = os.stat(p)
                c = self._cache.get(p)
                if not c or c[0] != st.st_mtime or c[1] != st.st_size:
                    c = (st.st_mtime, st.st_size, self._read(p))
                    self._cache[p] = c
                rows.extend(c[2])
            self.online = True
            return rows
        except OSError:
            self.online = False
            return [r for c in self._cache.values() for r in c[2]]

    def flush_pending(self):
        """把斷線期間暫存在本機的紀錄補寫到共用資料夾"""
        pend = self._read(self.pending_file)
        if not pend:
            return
        try:
            os.makedirs(self.logs_dir, exist_ok=True)
            self._append(self.my_file, pend)
            os.remove(self.pending_file)
            self.online = True
        except OSError:
            self.online = False

    def all_records(self):
        self.flush_pending()
        rows = self._read_shared() + self._read(self.pending_file)
        if not self.online:
            rows += self._read(self.backup_file)  # 離線時本機備份補上自己寫過的
        return rows

    def add(self, rec):
        """寫入一筆：本機備份一定寫；共用資料夾失敗就進待同步"""
        self._append(self.backup_file, [rec])
        try:
            self.flush_pending()
            os.makedirs(self.logs_dir, exist_ok=True)
            self._append(self.my_file, [rec])
            self.online = True
        except OSError:
            self._append(self.pending_file, [rec])
            self.online = False


def first_checkins(records):
    """同一工號只留最早的一筆 → {工號: 紀錄}"""
    first = {}
    for r in records:
        emp = norm_id(r["工號"])
        if emp not in first or parse_time(r["報到時間"]) < parse_time(first[emp]["報到時間"]):
            first[emp] = r
    return first


# ---------------------------------------------------------------- 匯出
def export_excel(records, roster, cutoff, sites, out_dir):
    """存成 Excel 檔（桌面版用）"""
    wb, n = build_workbook(records, roster, cutoff, sites)
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, f"報到名單_{tw_now():%Y%m%d_%H%M%S}.xlsx")
    wb.save(path)
    return path, n


def build_workbook(records, roster, cutoff, sites):
    """截止時間前的報到名單（每人最早一筆）＋各區統計＋未報到名單 → (Workbook, 人數)"""
    valid = sorted((r for r in records if parse_time(r["報到時間"]) < cutoff),
                   key=lambda r: parse_time(r["報到時間"]))
    first_map = first_checkins(valid)
    first = sorted(first_map.values(), key=lambda r: r["報到時間"])

    # 跨區重複：同一人在最早報到區域以外也有刷卡 → {工號: "八德 12/24 10:05、..."}
    others = {}
    for r in valid:
        emp = norm_id(r["工號"])
        if r["報到區域"] != first_map[emp]["報到區域"]:
            others.setdefault(emp, {}).setdefault(r["報到區域"], r["報到時間"])  # 每區只留最早一次
    dup = {emp: "、".join(f"{s} {t[5:16].replace('-', '/')}" for s, t in d.items())
           for emp, d in others.items()}
    dup_fill = PatternFill("solid", fgColor="FFF2CC")
    name_of = lambda r: (roster.by_id.get(norm_id(r["工號"])) or {}).get("姓名") or r["姓名"]

    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1F4E78")

    def sheet(ws, header, rows, widths):
        ws.append(header)
        for c in ws[1]:
            c.font, c.fill, c.alignment = head_font, head_fill, Alignment(horizontal="center")
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = "報到名單"
    sheet(ws, ["序號", "姓名", "工號", "報到區域", "報到時間", "跨區重複"],
          [[i, name_of(r), r["工號"], r["報到區域"], r["報到時間"],
            ("是：" + dup[norm_id(r["工號"])]) if norm_id(r["工號"]) in dup else ""]
           for i, r in enumerate(first, 1)],
          [8, 14, 14, 14, 22, 40])
    for row in ws.iter_rows(min_row=2):  # 跨區重複的整列標黃
        if row[5].value:
            for c in row:
                c.fill = dup_fill
    ws.auto_filter.ref = ws.dimensions  # 可直接篩選「跨區重複」欄

    count = {s: 0 for s in sites}
    for r in first:
        count[r["報到區域"]] = count.get(r["報到區域"], 0) + 1
    again = {}  # 已在別區報到、又到這區刷卡的人數
    for d in others.values():
        for s in d:
            again[s] = again.get(s, 0) + 1
    sheet(wb.create_sheet("各區統計"), ["報到區域", "報到人數", "其他區已報到、又來此區刷卡"],
          [[s, n, again.get(s, 0)] for s, n in count.items()]
          + [["合計", len(first), sum(again.values())]], [14, 10, 26])

    sheet(wb.create_sheet("跨區重複名單"), ["姓名", "工號", "首次報到區域", "首次報到時間", "其他區刷卡"],
          [[name_of(r), r["工號"], r["報到區域"], r["報到時間"], dup[norm_id(r["工號"])]]
           for r in first if norm_id(r["工號"]) in dup],
          [14, 14, 14, 22, 40])

    sheet(wb.create_sheet("新人手動登記"), ["姓名", "代號", "報到區域", "報到時間", "備註"],
          [[r["姓名"], r["工號"], r["報到區域"], r["報到時間"],
            str(r.get("輸入內容") or "").replace("手動登記", "").lstrip("：")]
           for r in first if norm_id(r["工號"]) not in roster.by_id],
          [14, 18, 14, 22, 30])

    done = {norm_id(r["工號"]) for r in first}
    sheet(wb.create_sheet("未報到名單"), ["姓名", "工號"],
          [[p["姓名"], p["工號"]] for p in roster.people if p["工號"] not in done], [14, 14])

    # 原名單＋報到結果：照原名單欄位與順序，後面加報到欄位；放第一頁，打開 Excel 就看到
    ws = wb.create_sheet("名單＋報到結果", 0)
    hdr = getattr(roster, "header", None) or ["工號", "姓名"]
    by_emp = {norm_id(r["工號"]): r for r in first}
    rows = []
    for p in roster.people:
        r = by_emp.get(p["工號"])
        base = p.get("_row") or [p["工號"], p["姓名"]]
        base = base + [""] * (len(hdr) - len(base))
        rows.append(base + (["已報到", r["報到區域"], r["報到時間"], dup.get(p["工號"], "")] if r
                            else ["未報到", "", "", ""]))
    # 名單外的人（新人手動登記）接在最後，工號、姓名放到原名單對應欄位
    cols = getattr(roster, "cols", None) or {"工號": 0, "姓名": 1}
    for r in first:
        emp = norm_id(r["工號"])
        if emp in roster.by_id:
            continue
        base = [""] * len(hdr)
        base[cols["工號"]], base[cols["姓名"]] = r["工號"], r["姓名"]
        rows.append(base + ["已報到（新人）", r["報到區域"], r["報到時間"], dup.get(emp, "")])
    sheet(ws, hdr + ["報到狀態", "報到區域", "報到時間", "跨區重複"], rows,
          [14] * len(hdr) + [10, 12, 20, 36])
    done_fill = PatternFill("solid", fgColor="E2EFDA")
    n = len(hdr)
    for row in ws.iter_rows(min_row=2):
        fill = dup_fill if row[n + 3].value else done_fill if str(row[n].value).startswith("已報到") else None
        if fill:
            for c in row:
                c.fill = fill
    ws.auto_filter.ref = ws.dimensions
    wb.active = 0
    return wb, len(first)


# ---------------------------------------------------------------- 畫面
class App:
    def __init__(self, root, cfg, roster):
        self.root, self.cfg, self.roster = root, cfg, roster
        self.store = None
        root.title(cfg["title"])
        root.geometry("900x640")
        self.show_site_select()

    # ---- 開啟時先選報到區域
    def show_site_select(self):
        self.frame = tk.Frame(self.root, padx=40, pady=40)
        self.frame.pack(fill="both", expand=True)
        tk.Label(self.frame, text=self.cfg["title"], font=("Microsoft JhengHei", 26, "bold")).pack(pady=(0, 10))
        tk.Label(self.frame, text="請選擇本台電腦的報到區域", font=("Microsoft JhengHei", 18)).pack(pady=(0, 30))
        for s in self.cfg["sites"]:
            tk.Button(self.frame, text=s, font=("Microsoft JhengHei", 20, "bold"), width=16, height=1,
                      bg="#DDEBF7", command=lambda s=s: self.start(s)).pack(pady=8)
        if self.roster.warnings:
            tk.Label(self.frame, text="名單提醒：" + "；".join(self.roster.warnings[:3]),
                     fg="#C00000", wraplength=780, font=("Microsoft JhengHei", 11)).pack(pady=(20, 0))

    def start(self, site):
        if not messagebox.askyesno("確認區域", f"本台電腦報到區域為「{site}」？"):
            return
        self.frame.destroy()
        self.store = LogStore(self.cfg["shared_dir"], self.cfg["local_dir"], site)
        self.build_main(site)
        self.refresh()

    # ---- 主畫面
    def build_main(self, site):
        f = tk.Frame(self.root, padx=20, pady=15)
        f.pack(fill="both", expand=True)
        top = tk.Frame(f)
        top.pack(fill="x")
        tk.Label(top, text=f"報到區域：{site}", font=("Microsoft JhengHei", 22, "bold"), fg="#1F4E78").pack(side="left")
        self.lbl_net = tk.Label(top, font=("Microsoft JhengHei", 12))
        self.lbl_net.pack(side="right")
        tk.Label(f, text=f"截止時間：{self.cfg['cutoff']:%Y/%m/%d %H:%M}　（刷卡或輸入工號後按 Enter）",
                 font=("Microsoft JhengHei", 12), fg="#555").pack(anchor="w", pady=(4, 10))

        self.entry = tk.Entry(f, font=("Consolas", 28), justify="center")
        self.entry.pack(fill="x", ipady=6)
        self.entry.bind("<Return>", self.on_scan)

        self.lbl_result = tk.Label(f, text="請刷卡", font=("Microsoft JhengHei", 30, "bold"), height=2)
        self.lbl_result.pack(fill="x", pady=10)
        self.lbl_stat = tk.Label(f, font=("Microsoft JhengHei", 14))
        self.lbl_stat.pack(anchor="w")

        cols = ("時間", "工號", "姓名", "結果")
        self.tree = ttk.Treeview(f, columns=cols, show="headings", height=10)
        for c, w in zip(cols, (180, 140, 160, 340)):
            self.tree.heading(c, text=c)
            self.tree.column(c, width=w, anchor="center")
        self.tree.pack(fill="both", expand=True, pady=8)

        btns = tk.Frame(f)
        btns.pack(fill="x")
        tk.Button(btns, text="匯出報到名單", font=("Microsoft JhengHei", 13), command=self.export).pack(side="right")
        tk.Button(btns, text="重新整理", font=("Microsoft JhengHei", 13), command=self.refresh).pack(side="right", padx=8)
        self.focus()

    def focus(self):
        self.entry.focus_set()

    def show(self, text, color):
        self.lbl_result.config(text=text, fg=color)

    def on_scan(self, _=None):
        raw = self.entry.get().strip()
        self.entry.delete(0, "end")
        if not raw:
            return
        now = tw_now()
        if now >= self.cfg["cutoff"]:
            self.show(f"報到已於 {self.cfg['cutoff']:%m/%d %H:%M} 截止", "#C00000")
            self.root.bell()
            return
        p = self.roster.lookup(raw)
        if not p:
            self.show(f"查無此卡號／工號：{raw}", "#C00000")
            self.log_row(now, raw, "", "查無資料")
            self.root.bell()
            return

        first = first_checkins(self.store.all_records())
        if p["工號"] in first:
            r = first[p["工號"]]
            msg = f"已於 {r['報到時間'][5:16]} 在「{r['報到區域']}」報到"
            self.show(f"{p['姓名']}　{msg}", "#C55A11")
            self.log_row(now, p["工號"], p["姓名"], msg)
        else:
            self.store.add({"報到時間": now.strftime(TIME_FMT), "工號": p["工號"], "姓名": p["姓名"],
                            "報到區域": self.store.site, "輸入內容": raw, "電腦名稱": self.store.host})
            self.show(f"{p['姓名']}　報到成功", "#00A040")
            self.log_row(now, p["工號"], p["姓名"], "報到成功")
        self.refresh(reload=False)

    def log_row(self, t, emp, name, result):
        self.tree.insert("", 0, values=(t.strftime(TIME_FMT), emp, name, result))

    def refresh(self, reload=True):
        """更新連線狀態與人數；reload=True 時由計時器觸發，順便補同步"""
        if reload and hasattr(self, "_timer"):
            self.root.after_cancel(self._timer)
        recs = self.store.all_records()
        valid = [r for r in recs if parse_time(r["報到時間"]) < self.cfg["cutoff"]]
        first = first_checkins(valid)
        mine = sum(1 for r in first.values() if r["報到區域"] == self.store.site)
        self.lbl_stat.config(text=f"本區已報到 {mine} 人　｜　全區已報到 {len(first)} / {len(self.roster.people)} 人")
        if self.store.online:
            self.lbl_net.config(text="● 共用資料夾連線正常", fg="#00A040")
        else:
            self.lbl_net.config(text="● 離線中：紀錄暫存本機，恢復後自動同步", fg="#C00000")
        if reload:
            self._timer = self.root.after(REFRESH_MS, self.refresh)
        self.focus()

    def export(self):
        recs = self.store.all_records()
        out_dir = os.path.join(self.cfg["shared_dir"] if self.store.online else self.cfg["local_dir"], "匯出")
        try:
            path, n = export_excel(recs, self.roster, self.cfg["cutoff"], self.cfg["sites"], out_dir)
        except OSError as e:
            messagebox.showerror("匯出失敗", str(e))
            return self.focus()
        note = "" if self.store.online else "\n\n注意：目前離線，只含本機看得到的紀錄。"
        messagebox.showinfo("匯出完成", f"共 {n} 人（截止 {self.cfg['cutoff']:%m/%d %H:%M} 前）\n{path}{note}")
        try:
            os.startfile(os.path.dirname(path))
        except OSError:
            pass
        self.focus()


def main():
    root = tk.Tk()
    root.withdraw()
    try:
        cfg = load_config()
        roster = Roster(cfg["roster"])
    except Exception as e:  # 設定或名單有問題就提示後結束
        messagebox.showerror("啟動失敗", str(e))
        return
    root.deiconify()
    App(root, cfg, roster)
    root.mainloop()


if __name__ == "__main__":
    main()
