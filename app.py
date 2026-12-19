#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
核銷憑證管理系統（單機版、跨平台：Windows / macOS / Linux）

- 資料庫：SQLite（data.db，放在程式／執行檔同一資料夾）
- 介面：本機瀏覽器 http://127.0.0.1:8765（只在本機，不連外網）
- 輸出：依 form_template.xlsx 格式，每筆核銷各產生一個獨立 Excel 檔，可單獨列印
- 編號：流水號「年度-0001」（每年重編）、日期編號「YYYMMDD-NN」（同日依序）

原始碼執行需求：Python 3.8+、openpyxl；打包後的執行檔則不需安裝任何東西。
"""
import json
import math
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import threading
import webbrowser
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, unquote, urlparse

try:
    import openpyxl
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
except ImportError:
    print("缺少 openpyxl，請改執行 install_and_run.py 自動安裝，或執行：pip install openpyxl")
    if sys.stdin and sys.stdin.isatty():
        try:
            input("按 Enter 結束…")
        except EOFError:
            pass
    sys.exit(1)

APP_NAME = "核銷憑證管理系統"
VERSION = "1.7.0"
PRINT_FONT_NAME = "標楷體"

# ---- 路徑 ----
# 原始碼執行：資料放在程式旁邊（可放隨身碟）
# 安裝版（打包後）：資料放在「文件／核銷憑證管理系統」，避免寫入程式安裝目錄
#   若執行檔旁有 portable.txt，則改為放在執行檔旁（可攜式）
FROZEN = getattr(sys, "frozen", False)
RES_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))


def _data_dir():
    if not FROZEN:
        return os.path.dirname(os.path.abspath(__file__))
    exe_dir = os.path.dirname(os.path.abspath(sys.executable))
    if os.path.exists(os.path.join(exe_dir, "portable.txt")):
        return exe_dir
    docs = os.path.join(os.path.expanduser("~"), "Documents")
    if not os.path.isdir(docs):
        docs = os.path.expanduser("~")
    return os.path.join(docs, APP_NAME)


DATA_DIR = _data_dir()
os.makedirs(DATA_DIR, exist_ok=True)
DB_PATH = os.path.join(DATA_DIR, "data.db")
TEMPLATE = os.path.join(DATA_DIR, "form_template.xlsx")       # 使用者可自行修改的範本
BUNDLED_TEMPLATE = os.path.join(RES_DIR, "form_template.xlsx")
STATIC = os.path.join(RES_DIR, "static")
if FROZEN and not os.path.isfile(os.path.join(STATIC, "index.html")):
    _alt_static = os.path.join(os.path.dirname(os.path.abspath(sys.executable)), "static")
    if os.path.isfile(os.path.join(_alt_static, "index.html")):
        STATIC = _alt_static
OUT_DIR = os.path.join(DATA_DIR, "輸出檔案")
BACKUP_DIR = os.path.join(DATA_DIR, "備份")
HOST, PORT = "127.0.0.1", 8765

# ---- 範本儲存格位置（對應「115-核銷憑證.xlsx」版面）----
CELL = {
    "budget": "C5",         # 預算科目（A5「憑證編號」依規定留空，不填入）
    "year": "K14", "month": "M14", "day": "O14",
    "purpose": "N17",       # 用途說明
    "payment_note": "A32",  # 代墊／逕付說明
}
ITEM_FIRST_ROW, ITEM_LAST_ROW = 17, 25   # 品項列（最多 9 列）
MAX_ITEMS = ITEM_LAST_ROW - ITEM_FIRST_ROW + 1
TEXT_FIELDS = ("title", "voucher_no", "budget", "purpose", "payment_note", "memo", "category")


# ============================ 工具 ============================
def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        if not math.isfinite(v):
            return None
        return int(v) if v.is_integer() else v
    s = str(v).strip().replace(",", "")
    if not s:
        return None
    try:
        f = float(s)
        if not math.isfinite(f):
            return None
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def norm_amt(v):
    r = round(float(v or 0), 2)
    return int(r) if r == int(r) else r


def item_subtotal(qty, price):
    q, p = to_num(qty), to_num(price)
    if q is None or p is None:
        return 0.0
    return round(float(q) * float(p), 2)


def _parse_date_int(raw, label):
    if raw is None or (isinstance(raw, str) and not raw.strip()):
        return None
    if isinstance(raw, bool):
        raise ValueError(f"{label}格式錯誤，請輸入整數")
    if isinstance(raw, int):
        return raw
    if isinstance(raw, float):
        if not math.isfinite(raw) or not raw.is_integer():
            raise ValueError(f"{label}須為整數")
        return int(raw)
    s = str(raw).strip()
    if not re.fullmatch(r"[+-]?\d+", s):
        raise ValueError(f"{label}格式錯誤，請輸入整數")
    return int(s)


def _clean_excel_text(val):
    if val is None:
        return None
    s = ILLEGAL_CHARACTERS_RE.sub("", str(val))
    return s if s != "" else None


def _set_text_cell(cell, val):
    s = _clean_excel_text(val)
    if s is None:
        cell.value = None
        return
    cell.value = s
    if s.startswith("="):
        cell.data_type = "s"


def safe_name(s, limit=60):
    cleaned = ILLEGAL_CHARACTERS_RE.sub("", str(s or ""))
    cleaned = re.sub(r'[\\/:*?"<>|\[\]\r\n\t]', "_", cleaned).strip()
    return cleaned[:limit] or "未命名"


def safe_sheet_title(rec):
    d_parts = [str(rec[k]) for k in ("year", "month", "day") if rec.get(k) is not None]
    d_str = ".".join(d_parts)
    title_str = str(rec.get("title") or "").strip()
    raw = f"{d_str} {title_str}".strip() if d_str else title_str
    cleaned = ILLEGAL_CHARACTERS_RE.sub("", raw)
    s = re.sub(r'[\\/:*?"<>|\[\]\r\n\t]', "_", cleaned).strip().strip("'")
    s = s[:31].strip().strip("'")
    return s or "核銷憑證"


def _clean_subproc_env():
    """清除 PyInstaller 注入的動態函式庫與 Python 環境變數，避免喚起系統 Excel/Numbers 閃退。"""
    env = os.environ.copy()
    for k in ("LD_LIBRARY_PATH", "DYLD_LIBRARY_PATH", "DYLD_FRAMEWORK_PATH", "PYTHONHOME", "PYTHONPATH"):
        env.pop(k, None)
    return env


def open_path(path):
    """跨平台開啟檔案或資料夾；若無預設 Excel 程式則嘗試常見試算表或於資料夾選中該檔。"""
    abs_path = os.path.abspath(path)
    is_dir = os.path.isdir(abs_path)
    env = _clean_subproc_env()
    last_err = ""
    try:
        if sys.platform.startswith("win"):
            try:
                os.startfile(abs_path)  # noqa: B606
                return {"opened": True, "revealed": False, "error": ""}
            except Exception as e:
                last_err = str(e)
                if not is_dir:
                    try:
                        subprocess.Popen(["explorer", "/select," + abs_path], env=env)
                        return {"opened": False, "revealed": True, "error": last_err}
                    except Exception:
                        pass
                return {"opened": False, "revealed": False, "error": last_err}

        if sys.platform == "darwin":
            open_bin = "/usr/bin/open" if os.path.exists("/usr/bin/open") else "open"
            r = subprocess.run([open_bin, abs_path], env=env, capture_output=True, text=True, timeout=8)
            if r.returncode == 0:
                return {"opened": True, "revealed": False, "error": ""}
            last_err = (r.stderr or r.stdout or f"exit {r.returncode}").strip()
            if not is_dir:
                for app_name in ("Microsoft Excel", "Numbers", "LibreOffice", "WPS Office"):
                    r2 = subprocess.run([open_bin, "-a", app_name, abs_path], env=env, capture_output=True, text=True, timeout=8)
                    if r2.returncode == 0:
                        return {"opened": True, "revealed": False, "error": ""}
                r3 = subprocess.run([open_bin, "-R", abs_path], env=env, capture_output=True, text=True, timeout=8)
                if r3.returncode == 0:
                    return {"opened": False, "revealed": True, "error": last_err}
            return {"opened": False, "revealed": False, "error": last_err}

        # Linux
        r = subprocess.run(["xdg-open", abs_path], env=env, capture_output=True, text=True, timeout=8)
        if r.returncode == 0:
            return {"opened": True, "revealed": False, "error": ""}
        last_err = (r.stderr or r.stdout or f"exit {r.returncode}").strip()
        if not is_dir:
            subprocess.Popen(["xdg-open", os.path.dirname(abs_path)], env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            return {"opened": False, "revealed": True, "error": last_err}
        return {"opened": False, "revealed": False, "error": last_err}
    except Exception as e:  # 沒有預設程式時不讓服務中斷
        print("無法開啟：", abs_path, e)
        return {"opened": False, "revealed": False, "error": str(e)}


# ============================ 資料庫 ============================
def db():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    return con


def init_db():
    with db() as con:
        con.executescript("""
        CREATE TABLE IF NOT EXISTS records(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            year INTEGER, month INTEGER, day INTEGER,
            title TEXT NOT NULL DEFAULT '',
            voucher_no TEXT DEFAULT '',
            budget TEXT DEFAULT '',
            purpose TEXT DEFAULT '',
            payment_note TEXT DEFAULT '',
            memo TEXT DEFAULT '',
            created_at TEXT, updated_at TEXT
        );
        CREATE TABLE IF NOT EXISTS items(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            record_id INTEGER NOT NULL REFERENCES records(id) ON DELETE CASCADE,
            seq INTEGER, name TEXT, spec TEXT, unit TEXT,
            qty REAL, price REAL
        );
        CREATE INDEX IF NOT EXISTS idx_items_rec ON items(record_id);
        CREATE TABLE IF NOT EXISTS options(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kind TEXT NOT NULL, value TEXT NOT NULL,
            UNIQUE(kind, value)
        );
        CREATE TABLE IF NOT EXISTS analysis_presets(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            config TEXT NOT NULL,
            created_at TEXT
        );
        CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT);
        """)
        cols = {r["name"] for r in con.execute("PRAGMA table_info(records)")}
        for c, t in (("serial_no", "INTEGER"), ("serial_year", "INTEGER"),
                     ("date_no", "TEXT"), ("category", "TEXT DEFAULT ''")):
            if c not in cols:
                con.execute(f"ALTER TABLE records ADD COLUMN {c} {t}")
        # 舊資料補編號（依日期先後）
        for r in con.execute("""SELECT id FROM records
                                WHERE serial_no IS NULL OR date_no IS NULL OR date_no=''
                                ORDER BY year, month, day, id""").fetchall():
            assign_numbers(con, r["id"])
    seed_options()
    seed_presets()


def date_prefix(y, m, d):
    if not (y and m and d):
        return ""
    return f"{int(y):03d}{int(m):02d}{int(d):02d}"


def assign_numbers(con, rid, serial=None, date_no=None):
    """流水號：每個民國年度從 1 起編；日期編號：YYYMMDD-NN（同日依序）。
    手動填寫者優先；空白、或年度／日期變更時自動重編。"""
    r = dict(con.execute("SELECT year,month,day,serial_no,serial_year,date_no FROM records WHERE id=?",
                         (rid,)).fetchone())
    y = r["year"]
    # --- 流水號 ---
    s = to_num(serial)
    if s is not None and (not isinstance(s, int) or s <= 0):
        s = None
    if s is not None and s == r["serial_no"] and r["serial_year"] != y:
        s = None  # 年度變更 → 重編
    if s is None and r["serial_no"] and r["serial_year"] == y:
        s = r["serial_no"]
    if s is None:
        mx = con.execute("SELECT MAX(serial_no) FROM records WHERE serial_year IS ? AND id<>?",
                         (y, rid)).fetchone()[0]
        s = (mx or 0) + 1
    # --- 日期編號 ---
    pre = date_prefix(y, r["month"], r["day"])
    dn = str(date_no or "").strip()
    if re.fullmatch(r"\d{7}-\d+", dn) and (not pre or not dn.startswith(pre + "-")):
        dn = ""  # 日期變更或清空日期 → 清除舊自動日期編號並視新日期重編
        r["date_no"] = ""
    if not dn:
        old = r["date_no"] or ""
        if pre and old.startswith(pre + "-"):
            dn = old
        elif pre:
            nums = [int(x[0].split("-")[-1]) for x in con.execute(
                "SELECT date_no FROM records WHERE date_no LIKE ? AND id<>?", (pre + "-%", rid))
                if x[0].split("-")[-1].isdigit()]
            dn = f"{pre}-{(max(nums) if nums else 0) + 1:02d}"
    con.execute("UPDATE records SET serial_no=?, serial_year=?, date_no=? WHERE id=?", (int(s), y, dn, rid))


def serial_text(rec):
    if not rec.get("serial_no"):
        return ""
    y = rec.get("serial_year") or rec.get("year")
    return f"{y}-{int(rec['serial_no']):04d}" if y else f"{int(rec['serial_no']):04d}"


def number_text(rec):
    parts = [serial_text(rec), rec.get("date_no") or "", rec.get("voucher_no") or ""]
    return "\n".join(p for p in parts if p)


def record_total(items):
    return norm_amt(sum(item_subtotal(i.get("qty"), i.get("price")) for i in items))


def get_record(rid):
    with db() as con:
        r = con.execute("SELECT * FROM records WHERE id=?", (rid,)).fetchone()
        if not r:
            return None
        rec = dict(r)
        rec["items"] = [dict(x) for x in con.execute(
            "SELECT name,spec,unit,qty,price FROM items WHERE record_id=? ORDER BY seq", (rid,))]
    for it in rec["items"]:
        it["qty"], it["price"] = to_num(it["qty"]), to_num(it["price"])
    rec["total"] = record_total(rec["items"])
    rec["serial_text"] = serial_text(rec)
    rec["number_text"] = number_text(rec)
    return rec


def list_records(q="", year=None):
    sql = """SELECT r.id,r.year,r.month,r.day,r.title,r.budget,r.payment_note,
                    COALESCE(r.category,'') AS category,
                    r.serial_no,r.serial_year,r.date_no
             FROM records r"""
    where, args = [], []
    q = (q or "").strip()
    ms = re.fullmatch(r"(\d{2,3})-(\d+)", q)
    if ms:  # 依「年度-流水號」查詢，例如 115-0001
        where.append("r.serial_year=? AND r.serial_no=?")
        args += [int(ms.group(1)), int(ms.group(2))]
    elif q:
        where.append("(r.title LIKE ? OR r.purpose LIKE ? OR r.budget LIKE ? OR r.payment_note LIKE ?"
                     " OR r.voucher_no LIKE ? OR r.date_no LIKE ? OR r.memo LIKE ? OR r.category LIKE ?"
                     " OR CAST(r.serial_no AS TEXT)=?"
                     " OR EXISTS(SELECT 1 FROM items x WHERE x.record_id=r.id AND x.name LIKE ?))")
        args += [f"%{q}%"] * 8 + [q.lstrip("0") or q, f"%{q}%"]
    if year is not None and str(year).strip() != "":
        y_int = _parse_date_int(year, "年度")
        where.append("r.year=?")
        args.append(y_int)
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY r.year DESC, r.serial_no DESC, r.id DESC"
    with db() as con:
        rows = [dict(x) for x in con.execute(sql, args)]
        if rows:
            rids = [r["id"] for r in rows]
            totals_map = {rid: 0.0 for rid in rids}
            for idx in range(0, len(rids), 500):
                chunk = rids[idx:idx + 500]
                ph = ",".join("?" * len(chunk))
                for it in con.execute(f"SELECT record_id, qty, price FROM items WHERE record_id IN ({ph})", chunk):
                    totals_map[it["record_id"]] += item_subtotal(it["qty"], it["price"])
            for r in rows:
                r["total"] = norm_amt(totals_map[r["id"]])
    for r in rows:
        r["serial_text"] = serial_text(r)
    return rows


def list_years():
    with db() as con:
        return [r[0] for r in con.execute(
            "SELECT DISTINCT year FROM records WHERE year IS NOT NULL ORDER BY year DESC")]


def save_record(data, rid=None, remember=True):
    items = [i for i in (data.get("items") or [])
             if any(str(i.get(k) if i.get(k) is not None else "").strip()
                    for k in ("name", "spec", "unit", "qty", "price"))]
    if len(items) > MAX_ITEMS:
        raise ValueError(f"品項最多 {MAX_ITEMS} 列（範本限制）")
    if not str(data.get("title") or "").strip():
        raise ValueError("請填寫「案件名稱」")
    y = _parse_date_int(data.get("year"), "年度")
    m = _parse_date_int(data.get("month"), "月份")
    d = _parse_date_int(data.get("day"), "日期")
    if y is not None and not (1 <= y <= 999):
        raise ValueError("民國年度需介於 1～999")
    if m is not None and not (1 <= m <= 12):
        raise ValueError("月份需介於 1～12")
    if d is not None and not (1 <= d <= 31):
        raise ValueError("日期需介於 1～31")
    if y is not None and m is not None and d is not None:
        try:
            date(y + 1911, m, d)
        except ValueError:
            raise ValueError(f"無效的曆法日期：民國 {y} 年 {m} 月 {d} 日")
    elif m is not None and d is not None:
        try:
            date(2024, m, d)
        except ValueError:
            raise ValueError(f"無效的日期：{m} 月 {d} 日")
    txt = {k: str(data.get(k) or "").strip() for k in TEXT_FIELDS}
    now = datetime.now().isoformat(timespec="seconds")
    vals = (y, m, d, txt["title"], txt["voucher_no"], txt["budget"], txt["purpose"],
            txt["payment_note"], txt["memo"], txt["category"])
    with db() as con:
        if rid:
            if not con.execute("SELECT 1 FROM records WHERE id=?", (rid,)).fetchone():
                raise ValueError("找不到資料")
            con.execute("""UPDATE records SET year=?,month=?,day=?,title=?,voucher_no=?,budget=?,purpose=?,
                           payment_note=?,memo=?,category=?,updated_at=? WHERE id=?""", vals + (now, rid))
            con.execute("DELETE FROM items WHERE record_id=?", (rid,))
        else:
            cur = con.execute("""INSERT INTO records(year,month,day,title,voucher_no,budget,purpose,
                                 payment_note,memo,category,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""",
                              vals + (now, now))
            rid = cur.lastrowid
        assign_numbers(con, rid, data.get("serial_no"), data.get("date_no"))
        for n, it in enumerate(items, 1):
            con.execute("INSERT INTO items(record_id,seq,name,spec,unit,qty,price) VALUES(?,?,?,?,?,?,?)",
                        (rid, n, str(it.get("name") or "").strip(), str(it.get("spec") or "").strip(),
                         str(it.get("unit") or "").strip(), to_num(it.get("qty")), to_num(it.get("price"))))
        if remember:  # 手動輸入的新科目／付款方式／統計分類自動記錄，留待以後續用
            for kind, v in (("budget", txt["budget"]), ("payment", txt["payment_note"]), ("category", txt["category"])):
                if v and not con.execute("SELECT 1 FROM options WHERE kind=? AND LOWER(value)=LOWER(?)", (kind, v)).fetchone():
                    con.execute("INSERT OR IGNORE INTO options(kind,value) VALUES(?,?)", (kind, v))
    return rid


# ============================ 選項清單（預算科目／付款方式／統計分類） ============================
DEFAULT_OPTIONS = {
    "budget": ["業務費", "特支費", "公共關係費"],
    "payment": ["該款項逕付廠商"],
    "category": ["水費", "電費", "電話／網路費", "油料費", "修繕維護費", "郵資快遞", "文具耗材", "活動／教學費"],
}


def seed_options():
    with db() as con:
        legacy = con.execute("SELECT v FROM meta WHERE k='options_seeded'").fetchone()
        for kind, vals in DEFAULT_OPTIONS.items():
            mk = f"options_seeded_{kind}"
            if con.execute("SELECT v FROM meta WHERE k=?", (mk,)).fetchone():
                continue
            # 升級自舊版時，budget/payment 若已 seeded 過則不重複覆蓋，只補新類別 category
            if legacy and kind in ("budget", "payment"):
                con.execute("INSERT OR REPLACE INTO meta(k,v) VALUES(?, '1')", (mk,))
                continue
            for v in vals:
                con.execute("INSERT OR IGNORE INTO options(kind,value) VALUES(?,?)", (kind, v))
            con.execute("INSERT OR REPLACE INTO meta(k,v) VALUES(?, '1')", (mk,))
        con.execute("INSERT OR REPLACE INTO meta(k,v) VALUES('options_seeded','1')")


def get_options():
    out = {k: [] for k in DEFAULT_OPTIONS}
    with db() as con:
        for r in con.execute("SELECT kind,value FROM options ORDER BY id"):
            out.setdefault(r["kind"], []).append(r["value"])
    return out


def get_used_options():
    col_map = {"budget": "budget", "payment": "payment_note", "category": "category"}
    out = {}
    with db() as con:
        for kind, col in col_map.items():
            rows = con.execute(
                f"SELECT DISTINCT TRIM({col}) AS v FROM records WHERE {col} IS NOT NULL AND TRIM({col}) <> ''"
            ).fetchall()
            out[kind] = sorted({r["v"] for r in rows if r["v"]})
    return out


def change_option(kind, value, action):
    if kind not in DEFAULT_OPTIONS:
        raise ValueError("選項類別錯誤")
    with db() as con:
        if action == "restore":
            for v in DEFAULT_OPTIONS[kind]:
                if not con.execute("SELECT 1 FROM options WHERE kind=? AND LOWER(value)=LOWER(?)", (kind, v)).fetchone():
                    con.execute("INSERT OR IGNORE INTO options(kind,value) VALUES(?,?)", (kind, v))
        else:
            value = str(value or "").strip()
            if not value:
                raise ValueError("請輸入內容")
            if action == "add":
                if not con.execute("SELECT 1 FROM options WHERE kind=? AND LOWER(value)=LOWER(?)", (kind, value)).fetchone():
                    con.execute("INSERT OR IGNORE INTO options(kind,value) VALUES(?,?)", (kind, value))
            elif action == "delete":
                con.execute("DELETE FROM options WHERE kind=? AND value=?", (kind, value))
            else:
                raise ValueError("未知操作")
    return get_options()


def delete_record(rid):
    with db() as con:
        con.execute("DELETE FROM records WHERE id=?", (rid,))


# ============================ 統計分析與自訂方案 ============================
DEFAULT_PRESETS = [
    ("各預算科目金額總額", {
        "group_by": "budget", "budgets": [], "payments": [], "categories": [],
        "keywords": "", "keyword_fields": ["title", "items", "purpose", "category"], "cat_kw_or": False,
    }),
    ("水費統計（按月）", {
        "group_by": "month", "budgets": [], "payments": [], "categories": ["水費"],
        "keywords": "水費, 自來水", "keyword_fields": ["title", "items", "purpose", "category"], "cat_kw_or": True,
    }),
    ("電費統計（按月）", {
        "group_by": "month", "budgets": [], "payments": [], "categories": ["電費"],
        "keywords": "電費, 台電, 用電", "keyword_fields": ["title", "items", "purpose", "category"], "cat_kw_or": True,
    }),
    ("水電費合計（按月）", {
        "group_by": "month", "budgets": [], "payments": [], "categories": ["水費", "電費"],
        "keywords": "水費, 電費, 水電, 自來水, 台電, 用電", "keyword_fields": ["title", "items", "purpose", "category"], "cat_kw_or": True,
    }),
    ("每月支出總額趨勢", {
        "group_by": "month", "budgets": [], "payments": [], "categories": [],
        "keywords": "", "keyword_fields": ["title", "items", "purpose", "category"], "cat_kw_or": False,
    }),
    ("各付款方式金額統計", {
        "group_by": "payment", "budgets": [], "payments": [], "categories": [],
        "keywords": "", "keyword_fields": ["title", "items", "purpose", "category"], "cat_kw_or": False,
    }),
]

GROUP_LABELS = {
    "budget": "預算科目",
    "month": "年／月",
    "year": "民國年度",
    "category": "統計分類",
    "payment": "付款方式",
    "item": "品項名稱",
}


def seed_presets():
    with db() as con:
        if not con.execute("SELECT v FROM meta WHERE k='presets_seeded'").fetchone():
            now = datetime.now().isoformat(timespec="seconds")
            for name, cfg in DEFAULT_PRESETS:
                con.execute("INSERT OR IGNORE INTO analysis_presets(name,config,created_at) VALUES(?,?,?)",
                            (name, json.dumps(cfg, ensure_ascii=False), now))
            con.execute("INSERT OR REPLACE INTO meta(k,v) VALUES('presets_seeded','1')")
            con.execute("INSERT OR REPLACE INTO meta(k,v) VALUES('preset_utility_v16','1')")
            return
        # v1.6 無痛升級：為既有未改名之預設「水電費合計（按月）」補上「用電」關鍵字（不影響自訂方案）
        if not con.execute("SELECT v FROM meta WHERE k='preset_utility_v16'").fetchone():
            row = con.execute("SELECT id, config FROM analysis_presets WHERE name=?",
                              ("水電費合計（按月）",)).fetchone()
            if row:
                try:
                    cfg = json.loads(row["config"])
                    kw = str(cfg.get("keywords") or "")
                    toks = [k.strip() for k in re.split(r"[,，、;\s]+", kw) if k.strip()]
                    if "用電" not in toks:
                        cfg["keywords"] = (kw.rstrip(",，、; ") + ", 用電") if kw.strip() else "用電"
                        con.execute("UPDATE analysis_presets SET config=? WHERE id=?",
                                    (json.dumps(cfg, ensure_ascii=False), row["id"]))
                except Exception:
                    pass
            con.execute("INSERT OR REPLACE INTO meta(k,v) VALUES('preset_utility_v16','1')")


def list_presets():
    with db() as con:
        rows = con.execute("SELECT id,name,config,created_at FROM analysis_presets ORDER BY id").fetchall()
    out = []
    for r in rows:
        try:
            cfg = json.loads(r["config"])
        except Exception:
            cfg = {}
        out.append({"id": r["id"], "name": r["name"], "config": cfg, "created_at": r["created_at"]})
    return out


def change_preset(action, name=None, config=None, pid=None):
    with db() as con:
        if action == "save":
            name = str(name or "").strip()
            if not name:
                raise ValueError("請輸入統計方案名稱")
            now = datetime.now().isoformat(timespec="seconds")
            raw = json.dumps(config or {}, ensure_ascii=False)
            con.execute("""INSERT INTO analysis_presets(name,config,created_at) VALUES(?,?,?)
                           ON CONFLICT(name) DO UPDATE SET config=excluded.config, created_at=excluded.created_at""",
                        (name, raw, now))
        elif action == "delete":
            pid_str = str(pid).strip() if pid is not None else ""
            name_str = str(name or "").strip()
            if pid_str:
                if not re.fullmatch(r"\d+", pid_str):
                    raise ValueError("方案 ID 格式錯誤")
                con.execute("DELETE FROM analysis_presets WHERE id=?", (int(pid_str),))
            elif name_str:
                con.execute("DELETE FROM analysis_presets WHERE name=?", (name_str,))
            else:
                raise ValueError("未指定欲刪除的方案")
        elif action == "restore":
            now = datetime.now().isoformat(timespec="seconds")
            for pname, cfg in DEFAULT_PRESETS:
                con.execute("INSERT OR IGNORE INTO analysis_presets(name,config,created_at) VALUES(?,?,?)",
                            (pname, json.dumps(cfg, ensure_ascii=False), now))
        else:
            raise ValueError("未知操作")
    return list_presets()


def _date_bound(y, m, d, is_end=False):
    y = to_num(y)
    if y is None:
        return None
    m = to_num(m)
    d = to_num(d)
    if m is None:
        m = 12 if is_end else 1
    if d is None:
        d = 31 if is_end else 1
    return int(y) * 10000 + int(m) * 100 + int(d)


def _fmt_date(y, m, d):
    y, m, d = to_num(y), to_num(m), to_num(d)
    if y is None:
        return ""
    parts = [f"{int(y)}年"]
    if m is not None:
        parts.append(f"{int(m)}月")
    if d is not None:
        parts.append(f"{int(d)}日")
    return "".join(parts)


def analyze_records(params):
    """依自訂欄位條件篩選並分組統計核銷資料。"""
    p = params or {}
    start_b = _date_bound(p.get("start_year"), p.get("start_month"), p.get("start_day"), is_end=False)
    end_b = _date_bound(p.get("end_year"), p.get("end_month"), p.get("end_day"), is_end=True)
    budgets = [str(x).strip() for x in (p.get("budgets") or []) if str(x).strip()]
    payments = [str(x).strip() for x in (p.get("payments") or []) if str(x).strip()]
    categories = [str(x).strip() for x in (p.get("categories") or []) if str(x).strip()]
    kw_raw = str(p.get("keywords") or "").strip()
    kw_tokens = [k.strip() for k in re.split(r"[,，、;\s]+", kw_raw) if k.strip()]
    keywords = [k.lower() for k in kw_tokens]
    kw_fields = p["keyword_fields"] if isinstance(p.get("keyword_fields"), list) else ["title", "items", "purpose", "category"]
    cat_kw_or = bool(p.get("cat_kw_or"))
    min_amt = to_num(p.get("min_amount"))
    max_amt = to_num(p.get("max_amount"))
    group_by = p.get("group_by") if p.get("group_by") in GROUP_LABELS else "budget"

    with db() as con:
        recs = [dict(r) for r in con.execute("""
            SELECT id, year, month, day, title, budget, purpose, payment_note, memo,
                   COALESCE(category, '') AS category, serial_no, serial_year, date_no
            FROM records ORDER BY year DESC, month DESC, day DESC, id DESC
        """)]
        items_by_rec = {}
        for it in con.execute("SELECT record_id, name, spec, unit, qty, price FROM items ORDER BY seq"):
            items_by_rec.setdefault(it["record_id"], []).append(dict(it))

    matched = []
    for r in recs:
        its = items_by_rec.get(r["id"], [])
        total = record_total(its)

        # 時間區間篩選
        if start_b is not None or end_b is not None:
            if r["year"] is None:
                continue
            r_num = int(r["year"]) * 10000 + int(r["month"] or 1) * 100 + int(r["day"] or 1)
            if start_b is not None and r_num < start_b:
                continue
            if end_b is not None and r_num > end_b:
                continue

        # 預算科目與付款方式篩選
        if budgets and (r["budget"] or "") not in budgets:
            continue
        if payments and (r["payment_note"] or "") not in payments:
            continue

        # 統計分類與關鍵字篩選（支援同時設定時「任一符合 OR」或「同時符合 AND」）
        cat_ok = (not categories) or ((r["category"] or "") in categories)
        if keywords:
            hay_parts = []
            if "title" in kw_fields:
                hay_parts.append(r["title"] or "")
            if "purpose" in kw_fields:
                hay_parts.append(r["purpose"] or "")
            if "memo" in kw_fields:
                hay_parts.append(r["memo"] or "")
            if "budget" in kw_fields:
                hay_parts.append(r["budget"] or "")
            if "payment_note" in kw_fields:
                hay_parts.append(r["payment_note"] or "")
            if "category" in kw_fields:
                hay_parts.append(r["category"] or "")
            if "items" in kw_fields:
                for it in its:
                    hay_parts.append(it["name"] or "")
                    hay_parts.append(it["spec"] or "")
            hay = "\n".join(hay_parts).lower()
            kw_ok = any(k in hay for k in keywords)
        else:
            kw_ok = True

        if categories and keywords and cat_kw_or:
            if not (cat_ok or kw_ok):
                continue
        else:
            if not (cat_ok and kw_ok):
                continue

        # 金額範圍篩選
        if min_amt is not None and total < min_amt:
            continue
        if max_amt is not None and total > max_amt:
            continue

        item_names = [i["name"] for i in its if i.get("name")]
        r_out = {
            "id": r["id"],
            "serial_text": serial_text(r),
            "date_no": r["date_no"] or "",
            "year": r["year"], "month": r["month"], "day": r["day"],
            "date_text": f"{r['year']}/{int(r['month']):02d}/{int(r['day']):02d}"
                         if (r["year"] and r["month"] and r["day"]) else _fmt_date(r["year"], r["month"], r["day"]),
            "title": r["title"],
            "category": r["category"] or "",
            "budget": r["budget"] or "",
            "payment_note": r["payment_note"] or "",
            "total": total,
            "items_count": len(its),
            "items_summary": "、".join(item_names[:3]) + ("…" if len(item_names) > 3 else ""),
            "_items": its,
        }
        matched.append(r_out)

    # ---- 分組彙總 ----
    buckets = {}
    if group_by == "item":
        for r in matched:
            for it in r["_items"]:
                k = (it.get("name") or "").strip() or "（未填品名）"
                amt = item_subtotal(it.get("qty"), it.get("price"))
                q = to_num(it.get("qty")) or 0
                b = buckets.setdefault(k, {"key": k, "count": 0, "qty": 0.0, "total": 0.0})
                b["count"] += 1
                b["qty"] += q
                b["total"] += amt
    else:
        for r in matched:
            sort_k = None
            if group_by == "budget":
                k = r["budget"] or "（未填預算科目）"
            elif group_by == "payment":
                k = r["payment_note"] or "（未填付款方式）"
            elif group_by == "category":
                k = r["category"] or "（未分類）"
            elif group_by == "year":
                if r["year"] is not None:
                    k = f"{r['year']} 年"
                    sort_k = (0, int(r["year"]))
                else:
                    k = "（未填年度）"
                    sort_k = (1, 0)
            else:  # month
                if r["year"] is not None and r["month"] is not None:
                    k = f"{r['year']}/{int(r['month']):02d}"
                    sort_k = (0, int(r["year"]), int(r["month"]))
                else:
                    k = "（未填年月）"
                    sort_k = (1, 0, 0)
            b = buckets.setdefault(k, {"key": k, "count": 0, "qty": None, "total": 0.0, "_sort": sort_k})
            b["count"] += 1
            b["total"] += r["total"]

    grand_total = round(sum(r["total"] for r in matched), 2)
    groups = list(buckets.values())
    if group_by in ("month", "year"):
        groups.sort(key=lambda x: x["_sort"])
    else:
        groups.sort(key=lambda x: (-round(x["total"], 2), x["key"]))

    for g in groups:
        g.pop("_sort", None)
        g["total"] = norm_amt(g["total"])
        if g["qty"] is not None:
            g["qty"] = norm_amt(g["qty"])
        g["pct"] = round((g["total"] / grand_total * 100), 1) if grand_total > 0 else 0.0

    totals = [r["total"] for r in matched]
    summary = {
        "count": len(matched),
        "total": norm_amt(grand_total),
        "avg": round(grand_total / len(matched), 1) if matched else 0,
        "max": max(totals) if totals else 0,
        "min": min(totals) if totals else 0,
        "item_count": sum(r["items_count"] for r in matched),
    }

    # 組合人類可讀的條件摘要
    conds = []
    if start_b is not None or end_b is not None:
        s_txt = _fmt_date(p.get("start_year"), p.get("start_month"), p.get("start_day")) or "最早期"
        e_txt = _fmt_date(p.get("end_year"), p.get("end_month"), p.get("end_day")) or "至今"
        conds.append(f"期間：{s_txt} ～ {e_txt}")
    if budgets:
        conds.append("預算科目：" + "、".join(budgets))
    if payments:
        conds.append("付款方式：" + "、".join(payments))
    if categories:
        conds.append("統計分類：" + "、".join(categories))
    if kw_tokens:
        conds.append("關鍵字：" + "、".join(kw_tokens) + ("（與分類採任一符合）" if (categories and cat_kw_or) else ""))
    if min_amt is not None or max_amt is not None:
        conds.append(f"金額：{min_amt if min_amt is not None else 0} ～ {max_amt if max_amt is not None else '不限'}")
    condition_text = " ｜ ".join(conds) if conds else "全部核銷資料（未設篩選條件）"

    for r in matched:
        r.pop("_items", None)

    return {
        "group_by": group_by,
        "group_label": GROUP_LABELS[group_by],
        "condition_text": condition_text,
        "summary": summary,
        "groups": groups,
        "records": matched,
    }


def _visual_lines(text):
    """將文字拆行並回傳每行視覺寬度（半形=1、全形/中文字=2）。"""
    if text is None:
        return []
    s = str(text)
    if not s:
        return []
    lines = []
    for raw in s.splitlines():
        w = 0.0
        for ch in raw:
            o = ord(ch)
            w += 1.0 if o < 128 else 2.0
        lines.append(w)
    return lines or [0.0]


def _fit_font_size(text, width_units_at_12pt, box_height_pt, max_pt, min_pt=8.0, step=0.5, max_lines=None):
    """依文字視覺寬度、換行數與儲存格寬高，計算不溢位且最美觀的標楷體字級。"""
    lines = _visual_lines(text)
    if not lines:
        return float(max_pt)
    pt = float(max_pt)
    while pt >= min_pt - 1e-6:
        # 字級越小，同一格可容納的字元寬度與行數越多
        cap_w = max(2.0, width_units_at_12pt * (12.0 / pt))
        avail_lines = max(1, int(box_height_pt / (pt * 1.32)))
        if max_lines is not None:
            avail_lines = min(avail_lines, max_lines)
        need_lines = 0
        for lw in lines:
            need_lines += max(1, math.ceil(lw / cap_w)) if lw > 0 else 1
        if need_lines <= avail_lines:
            return round(pt, 1)
        pt -= step
    return float(min_pt)


def _apply_print_font(cell, size, bold=None, color=None, wrap=None, horizontal=None, vertical=None):
    """將儲存格套用標楷體與指定字級，同時保留原本樣式與對齊屬性。"""
    old_f = cell.font
    cell.font = Font(
        name=PRINT_FONT_NAME,
        size=size,
        bold=old_f.bold if bold is None else bold,
        italic=old_f.italic if old_f else False,
        underline=old_f.underline if old_f else None,
        strike=old_f.strike if old_f else None,
        color=old_f.color if color is None else color,
    )
    if wrap is not None or horizontal is not None or vertical is not None:
        old_a = cell.alignment
        cell.alignment = Alignment(
            horizontal=old_a.horizontal if horizontal is None else horizontal,
            vertical=old_a.vertical if vertical is None else vertical,
            wrap_text=old_a.wrap_text if wrap is None else wrap,
            shrink_to_fit=False,
        )


def export_analysis_excel(params, out_dir=None):
    """將統計分析結果匯出為可列印的標楷體美化 Excel 報表（統計彙總 + 符合明細）。"""
    out_dir = out_dir or OUT_DIR
    os.makedirs(out_dir, exist_ok=True)
    res = analyze_records(params)
    report_name = str((params or {}).get("report_name") or "").strip() or f"{res['group_label']}統計"

    wb = openpyxl.Workbook()
    thin = Side(style="thin", color="CBD5E1")
    med_b = Side(style="medium", color="1F4E79")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    tot_border = Border(left=thin, right=thin, top=med_b, bottom=med_b)
    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    sub_fill = PatternFill("solid", fgColor="E9EFF7")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    tot_fill = PatternFill("solid", fgColor="FFF2CC")
    hdr_font = Font(name=PRINT_FONT_NAME, size=12, bold=True, color="FFFFFF")
    bold_font = Font(name=PRINT_FONT_NAME, size=11.5, bold=True, color="0F172A")
    base_font = Font(name=PRINT_FONT_NAME, size=11.5, color="1E293B")
    meta_font = Font(name=PRINT_FONT_NAME, size=10.5, color="475569")
    title_font = Font(name=PRINT_FONT_NAME, size=16, bold=True, color="1F4E79")

    # --- 工作表 1：統計彙總 ---
    ws = wb.active
    ws.title = "統計彙總"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    _set_text_cell(ws["A1"], f"{APP_NAME} — {report_name}")
    ws["A1"].font = title_font
    ws.row_dimensions[1].height = 28
    _set_text_cell(ws["A2"], f"統計條件：{res['condition_text']}")
    ws["A2"].font = meta_font
    ws.row_dimensions[2].height = 20
    _set_text_cell(ws["A3"], f"分組依據：{res['group_label']} ｜ 產出時間：{datetime.now():%Y-%m-%d %H:%M}")
    ws["A3"].font = meta_font
    ws.row_dimensions[3].height = 20

    s = res["summary"]
    kpi_headers = ["符合筆數", "總金額（元）", "平均單筆（元）", "最高單筆（元）"]
    kpi_vals = [s["count"], s["total"], s["avg"], s["max"]]
    kpi_fmts = ["#,##0", "#,##0.##", "#,##0.#", "#,##0.##"]
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 26
    for idx, (h, v, nfmt) in enumerate(zip(kpi_headers, kpi_vals, kpi_fmts), 1):
        c1 = ws.cell(5, idx, h)
        c1.font = bold_font
        c1.fill = sub_fill
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c1.border = border
        c2 = ws.cell(6, idx, v)
        c2.font = Font(name=PRINT_FONT_NAME, size=13, bold=True, color="1F4E79" if idx == 2 else "0F172A")
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c2.number_format = nfmt
        c2.border = border

    is_item = res["group_by"] == "item"
    headers = [res["group_label"], "筆數" if not is_item else "出現次數"]
    if is_item:
        headers.append("累計數量")
    headers += ["金額合計（元）", "佔比"]
    row0 = 8
    ws.row_dimensions[row0].height = 26
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row0, ci, h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    for ri, g in enumerate(res["groups"], row0 + 1):
        vals = [g["key"], g["count"]]
        if is_item:
            vals.append(g["qty"])
        vals += [g["total"], g["pct"] / 100.0]
        is_alt = (ri - row0) % 2 == 0
        key_pt = _fit_font_size(g["key"], 26.0, 22.0, 11.5, 9.0, max_lines=2)
        ws.row_dimensions[ri].height = 24 if key_pt >= 11.0 else 30
        for ci, v in enumerate(vals, 1):
            c = ws.cell(ri, ci)
            if ci == 1:
                _set_text_cell(c, v)
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                c.font = Font(name=PRINT_FONT_NAME, size=key_pt, color="1E293B")
            else:
                c.value = v
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "0.0%" if ci == len(vals) else "#,##0.##"
                c.font = base_font
            if is_alt:
                c.fill = zebra_fill
            c.border = border

    tot_row = row0 + len(res["groups"]) + 1
    ws.row_dimensions[tot_row].height = 26
    amt_col = 4 if is_item else 3
    amt_let = openpyxl.utils.get_column_letter(amt_col)
    cnt_let = "B"
    ws.cell(tot_row, 1, "合計").font = bold_font
    ws.cell(tot_row, 2, f"=SUM({cnt_let}{row0+1}:{cnt_let}{tot_row-1})" if res["groups"] else 0)
    if is_item:
        ws.cell(tot_row, 3, f"=SUM(C{row0+1}:C{tot_row-1})" if res["groups"] else 0)
    ws.cell(tot_row, amt_col, f"=SUM({amt_let}{row0+1}:{amt_let}{tot_row-1})" if res["groups"] else 0)
    ws.cell(tot_row, amt_col + 1, 1.0 if (res["groups"] and s["total"] > 0) else 0.0)
    for ci in range(1, len(headers) + 1):
        c = ws.cell(tot_row, ci)
        c.font = bold_font
        c.fill = tot_fill
        c.border = tot_border
        if ci == len(headers):
            c.number_format = "0.0%"
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif ci > 1:
            c.number_format = "#,##0.##"
            c.alignment = Alignment(horizontal="right", vertical="center")
        else:
            c.alignment = Alignment(horizontal="left", vertical="center")

    widths = [30, 14, 14, 19, 12] if is_item else [30, 14, 19, 14]
    for ci, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w

    # --- 工作表 2：符合明細 ---
    ws2 = wb.create_sheet("符合明細")
    ws2.page_setup.paperSize = ws2.PAPERSIZE_A4
    ws2.page_setup.orientation = ws2.ORIENTATION_LANDSCAPE
    ws2.sheet_properties.pageSetUpPr.fitToPage = True
    ws2.page_setup.fitToWidth = 1
    ws2.page_setup.fitToHeight = 0
    ws2.print_title_rows = "1:1"

    d_headers = ["流水號", "日期", "案件名稱", "統計分類", "預算科目", "付款方式", "品項摘要", "金額（元）"]
    d_widths = [13, 13, 28, 14, 16, 22, 32, 16]
    ws2.row_dimensions[1].height = 26
    for ci, h in enumerate(d_headers, 1):
        c = ws2.cell(1, ci, h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    for ri, r in enumerate(res["records"], 2):
        vals = [r["serial_text"], r["date_text"], r["title"], r["category"],
                r["budget"], r["payment_note"], r["items_summary"], r["total"]]
        is_alt = ri % 2 == 1
        row_h = 23
        for ci, v in enumerate(vals, 1):
            c = ws2.cell(ri, ci)
            if ci == 8:
                c.value = v
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0.##"
                c.font = base_font
            else:
                _set_text_cell(c, v)
                pt = _fit_font_size(v, d_widths[ci - 1] - 2, 26.0, 11.5, 9.0, max_lines=2)
                if pt < 11.0:
                    row_h = max(row_h, 30)
                c.font = Font(name=PRINT_FONT_NAME, size=pt, color="1E293B")
                c.alignment = Alignment(
                    horizontal="center" if ci in (1, 2) else "left",
                    vertical="center",
                    wrap_text=True,
                )
            if is_alt:
                c.fill = zebra_fill
            c.border = border
        ws2.row_dimensions[ri].height = row_h

    d_tot = len(res["records"]) + 2
    ws2.row_dimensions[d_tot].height = 26
    ws2.cell(d_tot, 1, "合計")
    ws2.cell(d_tot, 2, f"共 {len(res['records'])} 筆")
    ws2.cell(d_tot, 8, f"=SUM(H2:H{d_tot-1})" if res["records"] else 0)
    for ci in range(1, 9):
        c = ws2.cell(d_tot, ci)
        c.font = bold_font
        c.fill = tot_fill
        c.border = tot_border
        if ci == 8:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "#,##0.##"
        else:
            c.alignment = Alignment(horizontal="center" if ci in (1, 2) else "left", vertical="center")

    for ci, w in enumerate(d_widths, 1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w

    wb.calculation.fullCalcOnLoad = True
    fname = f"統計報表_{datetime.now():%Y%m%d_%H%M%S}_{safe_name(report_name, 30)}.xlsx"
    path = os.path.join(out_dir, fname)
    wb.save(path)
    return path


def backup_db():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    dst = os.path.join(BACKUP_DIR, f"data_{datetime.now():%Y%m%d_%H%M%S}.db")
    with db() as src, sqlite3.connect(dst) as out:
        src.backup(out)
    return dst


# ============================ Excel 輸出 ============================
def ensure_template():
    if not os.path.exists(TEMPLATE):
        if os.path.exists(BUNDLED_TEMPLATE) and os.path.abspath(BUNDLED_TEMPLATE) != os.path.abspath(TEMPLATE):
            shutil.copyfile(BUNDLED_TEMPLATE, TEMPLATE)
        else:
            raise FileNotFoundError("找不到範本 form_template.xlsx")


def record_filename(rec):
    d = rec.get("date_no") or ".".join(str(rec[k]) for k in ("year", "month", "day") if rec.get(k) is not None)
    s = serial_text(rec) or f"{rec['id']:04d}"
    prefix = f"{s}_{d}" if d else s
    return f"{prefix} {safe_name(rec['title'])}.xlsx"


def _unique_export_path(out_dir, fname, used_paths=None):
    cand = os.path.join(out_dir, fname)
    if used_paths is None:
        return cand
    base, ext = os.path.splitext(fname)
    norm = os.path.normcase(os.path.abspath(cand))
    idx = 2
    while norm in used_paths:
        cand = os.path.join(out_dir, f"{base} ({idx}){ext}")
        norm = os.path.normcase(os.path.abspath(cand))
        idx += 1
    used_paths.add(norm)
    return cand


def export_record(rid, out_dir=None, used_paths=None):
    out_dir = out_dir or OUT_DIR
    rec = get_record(rid)
    if not rec:
        raise LookupError("找不到資料")
    ensure_template()
    os.makedirs(out_dir, exist_ok=True)
    wb = openpyxl.load_workbook(TEMPLATE)
    ws = wb.worksheets[0]
    ws.title = safe_sheet_title(rec)
    for key, ref in CELL.items():
        v = rec.get(key)
        if key in ("year", "month", "day"):
            ws[ref].value = v if v not in ("", None) else None
            _apply_print_font(ws[ref], 12.0)
        else:
            _set_text_cell(ws[ref], v if v not in ("", None) else None)

    ws["A5"].value = None   # 憑證編號固定留空
    _apply_print_font(ws["A5"], 12.0)

    # 依輸入字數自動調整憑證主欄位之標楷體字級，兼顧美觀與不裁切
    budget_txt = rec.get("budget") or ""
    _apply_print_font(
        ws["C5"],
        _fit_font_size(budget_txt, 19.0, 44.0, 14.0, 8.5, max_lines=3),
        wrap=True, horizontal="center", vertical="center",
    )

    purpose_txt = rec.get("purpose") or ""
    ws["L5"].value = '=IF(N17="","",N17)'   # 空白用途不顯示 0
    _apply_print_font(
        ws["L5"],
        _fit_font_size(purpose_txt, 22.0, 44.0, 11.5, 7.5, max_lines=4),
        wrap=True, horizontal="left", vertical="center",
    )
    _apply_print_font(
        ws["N17"],
        _fit_font_size(purpose_txt, 17.5, 176.0, 13.5, 8.0, max_lines=14),
        wrap=True, horizontal="center", vertical="center",
    )

    pay_txt = rec.get("payment_note") or ""
    _apply_print_font(
        ws["A32"],
        _fit_font_size(pay_txt, 33.0, 21.0, 15.0, 8.5, max_lines=2),
        wrap=True, horizontal="center", vertical="center",
    )

    # 依總金額位數調整 G5 與 L26 字級，避免大額出現 ###
    tot_str = f"${rec['total']:,.0f}" if rec.get("total") else "$0"
    _apply_print_font(ws["G5"], _fit_font_size(tot_str, 13.5, 44.0, 16.0, 10.5, max_lines=1))
    _apply_print_font(ws["L26"], _fit_font_size(tot_str, 10.0, 22.0, 12.0, 9.0, max_lines=1))

    for n in range(MAX_ITEMS):
        r = ITEM_FIRST_ROW + n
        for col in "AFIJKL":
            ws[f"{col}{r}"].value = None
        if n < len(rec["items"]):
            it = rec["items"][n]
            name_txt = it["name"] or ""
            spec_txt = it["spec"] or ""
            unit_txt = it["unit"] or ""
            _set_text_cell(ws[f"A{r}"], name_txt or None)
            _set_text_cell(ws[f"F{r}"], spec_txt or None)
            _set_text_cell(ws[f"I{r}"], unit_txt or None)
            ws[f"J{r}"].value = it["qty"]
            ws[f"K{r}"].value = it["price"]

            name_pt = _fit_font_size(name_txt, 24.0, 20.0, 12.0, 8.0, max_lines=2)
            _apply_print_font(ws[f"A{r}"], name_pt, wrap=(name_pt < 11.5), vertical="center")

            spec_pt = _fit_font_size(spec_txt, 14.5, 20.0, 11.0, 7.5, max_lines=2)
            _apply_print_font(ws[f"F{r}"], spec_pt, wrap=(spec_pt < 10.5), vertical="center")

            unit_pt = _fit_font_size(unit_txt, 5.2, 20.0, 12.0, 8.0, max_lines=1)
            _apply_print_font(ws[f"I{r}"], unit_pt, horizontal="center", vertical="center")

            qty_str = f"{it['qty']:g}" if it["qty"] is not None else ""
            price_str = f"{it['price']:,.2f}".rstrip("0").rstrip(".") if it["price"] is not None else ""
            _apply_print_font(ws[f"J{r}"], _fit_font_size(qty_str, 5.6, 20.0, 12.0, 8.5, max_lines=1), vertical="center")
            _apply_print_font(ws[f"K{r}"], _fit_font_size(price_str, 8.2, 20.0, 12.0, 8.5, max_lines=1), vertical="center")

            if it["qty"] is not None or it["price"] is not None:
                ws[f"L{r}"].value = f"=J{r}*K{r}"
                sub_val = (it["qty"] or 0) * (it["price"] or 0)
                sub_str = f"{sub_val:,.0f}"
                _apply_print_font(ws[f"L{r}"], _fit_font_size(sub_str, 10.0, 20.0, 12.0, 8.5, max_lines=1), vertical="center")
            else:
                _apply_print_font(ws[f"L{r}"], 12.0, vertical="center")
        else:
            for col, sz in (("A", 12.0), ("F", 10.5), ("I", 12.0), ("J", 12.0), ("K", 12.0), ("L", 12.0)):
                _apply_print_font(ws[f"{col}{r}"], sz, vertical="center")

    wb.calculation.fullCalcOnLoad = True   # 開檔時重算金額與總計
    path = _unique_export_path(out_dir, record_filename(rec), used_paths)
    wb.save(path)
    return path


def export_all_records(ids=None, out_dir=None):
    out_dir = out_dir or OUT_DIR
    os.makedirs(out_dir, exist_ok=True)
    rec_ids = [int(i) for i in ids] if ids else [r["id"] for r in list_records()]
    used_paths = set()
    return [export_record(rid, out_dir=out_dir, used_paths=used_paths) for rid in rec_ids]


# ============================ 匯入既有 Excel ============================
def _clean(v):
    if v is None:
        return ""
    s = ILLEGAL_CHARACTERS_RE.sub("", str(v)).strip()
    return "" if s.startswith("=") else s


def import_workbook(path):
    """把舊的多工作表核銷檔逐張匯入資料庫，回傳 (匯入數, 略過清單)。"""
    wb = openpyxl.load_workbook(path)
    with db() as con:
        existing = {(r["year"], r["month"], r["day"], r["title"]) for r in con.execute(
            "SELECT year,month,day,title FROM records")}
    skipped, pending = [], []
    for ws in wb.worksheets:
        try:
            date_row = total_row = None
            for r in range(1, min(ws.max_row, 60) + 1):
                if date_row is None and str(ws.cell(r, 9).value or "").strip() == "中華民國":
                    date_row = r
                if date_row and str(ws.cell(r, 1).value or "").replace(" ", "") == "總計":
                    total_row = r
                    break
            if not date_row or not total_row:
                skipped.append(f"{ws.title}（版面不符）")
                continue
            first = date_row + 3
            y, m, d = (to_num(ws.cell(date_row, c).value) for c in (11, 13, 15))
            items = []
            for r in range(first, total_row):
                name, spec, unit = (_clean(ws.cell(r, c).value) for c in (1, 6, 9))
                qty, price, amt = (to_num(ws.cell(r, c).value) for c in (10, 11, 12))
                if qty is None and price is None and amt is not None:
                    qty, price = 1, amt
                elif qty is None and price is not None and amt is not None and abs(price - amt) < 1e-6:
                    qty = 1
                if not (name or spec or unit) and qty is None and price is None:
                    continue
                items.append({"name": name, "spec": spec, "unit": unit, "qty": qty, "price": price})
            title = ws.title.strip()
            mt = re.match(r"^\d{2,3}\.\d{1,2}\.\d{1,2}\s*(.*)$", title)
            if mt and mt.group(1):
                title = mt.group(1).strip()
            note = ""
            for r in range(total_row + 1, min(ws.max_row, total_row + 12) + 1):
                if "領款" in str(ws.cell(r, 9).value or ""):
                    note = _clean(ws.cell(r, 1).value)
                    break
            key = (y, m, d, title)
            if key in existing:
                skipped.append(f"{ws.title}（已存在）")
                continue
            existing.add(key)
            pending.append({"year": y, "month": m, "day": d, "title": title,
                            "budget": _clean(ws["C5"].value), "voucher_no": "",
                            "purpose": _clean(ws.cell(first, 14).value), "payment_note": note,
                            "items": items[:MAX_ITEMS],
                            "memo": f"匯入自：{os.path.basename(path)}／{ws.title}"
                                    + ("（品項超過9列已截斷）" if len(items) > MAX_ITEMS else "")})
        except Exception as e:  # 單張失敗不影響其他
            skipped.append(f"{ws.title}（{e}）")
    # 依日期先後存入，流水號／日期編號才會照時間順序
    pending.sort(key=lambda x: (x["year"] or 0, x["month"] or 0, x["day"] or 0))
    ok = 0
    for rec in pending:
        try:
            save_record(rec, remember=False)
            ok += 1
        except Exception as e:
            skipped.append(f"{rec['title']}（{e}）")
    return ok, skipped


# ============================ HTTP 介面 ============================
class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype="application/json; charset=utf-8", extra=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        elif isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _raw(self):
        n = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(n) if n else b""

    def _json(self):
        raw = self._raw()
        return json.loads(raw.decode("utf-8")) if raw else {}

    def _err(self, e, code=400):
        self._send(code, {"error": str(e)})

    def _local_only(self):
        # 防止其他網站透過瀏覽器呼叫本機 API
        host = (self.headers.get("Host") or "").split(":")[0]
        return host in ("127.0.0.1", "localhost")

    def do_GET(self):
        if not self._local_only():
            return self._err("forbidden", 403)
        u = urlparse(self.path)
        p, qs = u.path, parse_qs(u.query)
        try:
            if p in ("/", "/index.html"):
                with open(os.path.join(STATIC, "index.html"), "rb") as f:
                    return self._send(200, f.read(), "text/html; charset=utf-8")
            if p in ("/manual", "/manual.html"):
                mpath = os.path.join(STATIC, "manual.html")
                if not os.path.isfile(mpath):
                    return self._err("找不到使用說明手冊（manual.html）", 404)
                with open(mpath, "rb") as f:
                    return self._send(200, f.read(), "text/html; charset=utf-8")
            if p == "/api/options":
                return self._send(200, {**get_options(), "_defaults": DEFAULT_OPTIONS, "_used": get_used_options()})
            if p == "/api/presets":
                return self._send(200, list_presets())
            if p == "/api/info":
                return self._send(200, {"app": APP_NAME, "version": VERSION, "max_items": MAX_ITEMS,
                                        "out_dir": OUT_DIR, "db": DB_PATH, "years": list_years()})
            if p == "/api/records":
                return self._send(200, list_records(qs.get("q", [""])[0], qs.get("year", [None])[0] or None))
            m = re.fullmatch(r"/api/records/(\d+)", p)
            if m:
                rec = get_record(int(m.group(1)))
                return self._send(200, rec) if rec else self._err("找不到資料", 404)
            m = re.fullmatch(r"/api/records/(\d+)/download", p)
            if m:
                path = export_record(int(m.group(1)))
                with open(path, "rb") as f:
                    data = f.read()
                return self._send(200, data, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                  {"Content-Disposition": "attachment; filename*=UTF-8''"
                                   + quote(os.path.basename(path))})
            if p.startswith("/api/out/"):
                fname = os.path.basename(unquote(p[len("/api/out/"):]))
                if not fname or not fname.lower().endswith(".xlsx"):
                    return self._err("無效檔案名稱", 400)
                fpath = os.path.abspath(os.path.join(OUT_DIR, fname))
                if not fpath.startswith(os.path.abspath(OUT_DIR) + os.sep) or not os.path.isfile(fpath):
                    return self._err("找不到檔案", 404)
                with open(fpath, "rb") as f:
                    data = f.read()
                return self._send(200, data, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                  {"Content-Disposition": "attachment; filename*=UTF-8''" + quote(fname)})
            self._err("Not found", 404)
        except LookupError as e:
            self._err(e, 404)
        except ValueError as e:
            self._err(e, 400)
        except Exception as e:
            self._err(e, 500)

    def do_POST(self):
        if not self._local_only():
            return self._err("forbidden", 403)
        p = urlparse(self.path).path
        try:
            if p == "/api/records":
                return self._send(200, {"id": save_record(self._json())})
            m = re.fullmatch(r"/api/records/(\d+)", p)
            if m:
                return self._send(200, {"id": save_record(self._json(), int(m.group(1)))})
            m = re.fullmatch(r"/api/records/(\d+)/delete", p)
            if m:
                delete_record(int(m.group(1)))
                return self._send(200, {"ok": True})
            m = re.fullmatch(r"/api/records/(\d+)/export", p)
            if m:
                b = self._json()
                path = export_record(int(m.group(1)))
                info = {"path": path, "filename": os.path.basename(path), "opened": False, "revealed": False, "error": ""}
                if b.get("open"):
                    info.update(open_path(path))
                return self._send(200, info)
            if p == "/api/export_all":
                b = self._json()
                paths = export_all_records(b.get("ids"))
                if b.get("open", True):
                    open_path(OUT_DIR)
                return self._send(200, {"count": len(paths), "dir": OUT_DIR})
            if p == "/api/open_dir":
                os.makedirs(OUT_DIR, exist_ok=True)
                open_path(OUT_DIR)
                return self._send(200, {"ok": True})
            if p == "/api/options":
                b = self._json()
                return self._send(200, {**change_option(b.get("kind"), b.get("value"), b.get("action")),
                                        "_defaults": DEFAULT_OPTIONS, "_used": get_used_options()})
            if p == "/api/presets":
                b = self._json()
                return self._send(200, change_preset(b.get("action"), b.get("name"), b.get("config"), b.get("id")))
            if p == "/api/analyze":
                return self._send(200, analyze_records(self._json()))
            if p == "/api/analyze/export":
                b = self._json()
                path = export_analysis_excel(b)
                info = {"path": path, "filename": os.path.basename(path), "opened": False, "revealed": False, "error": ""}
                if b.get("open"):
                    info.update(open_path(path))
                return self._send(200, info)
            if p == "/api/backup":
                return self._send(200, {"path": backup_db()})
            if p == "/api/shutdown":
                self._send(200, {"ok": True})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
                return
            if p == "/api/import":
                raw = self._raw()
                name = safe_name(unquote(self.headers.get("X-Filename", "匯入檔.xlsx")))
                tmp = os.path.join(DATA_DIR, "_import_" + name)
                with open(tmp, "wb") as f:
                    f.write(raw)
                try:
                    backup_db()
                    ok, skipped = import_workbook(tmp)
                finally:
                    if os.path.exists(tmp):
                        os.remove(tmp)
                return self._send(200, {"imported": ok, "skipped": skipped})
            self._err("Not found", 404)
        except LookupError as e:
            self._err(e, 404)
        except Exception as e:
            self._err(e)


def main():
    port = PORT
    for idx, arg in enumerate(sys.argv[1:], 1):
        if arg == "--port" and idx + 1 < len(sys.argv):
            try:
                port = int(sys.argv[idx + 1])
            except ValueError:
                pass
        elif arg.startswith("--port="):
            try:
                port = int(arg.split("=", 1)[1])
            except ValueError:
                pass
    os.chdir(DATA_DIR)
    init_db()
    ensure_template()
    os.makedirs(OUT_DIR, exist_ok=True)
    url = f"http://{HOST}:{port}/"
    try:
        srv = ThreadingHTTPServer((HOST, port), Handler)
    except OSError:
        print(f"連接埠 {port} 已被使用，程式可能已在執行中，直接開啟瀏覽器。")
        if "--no-browser" not in sys.argv:
            webbrowser.open(url)
        return
    print("=" * 56)
    print(f" {APP_NAME} v{VERSION} 已啟動")
    print(f" 網址：{url}")
    print(f" 資料庫：{DB_PATH}")
    print(f" 輸出資料夾：{OUT_DIR}")
    print(" 使用完畢請按網頁右上「結束程式」，或關閉此視窗。")
    print("=" * 56)
    if "--no-browser" not in sys.argv:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    print("程式已結束。")


if __name__ == "__main__":
    main()
