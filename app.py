# -*- coding: utf-8 -*-
"""RT 探伤委托单生成工具（本地 Web 版）。

逻辑 1:1 移植自焊接数据库.xlsm 中的 VBA 模块「RT委托单生成」。
"""
from __future__ import annotations

import datetime as dt
import importlib.util
import json
import os
import platform
import re
import shutil
import sqlite3
import sys
import threading
import time
import uuid
import webbrowser
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from werkzeug.exceptions import HTTPException

import features
import source_sync
import sht3503
import pkg_data
import pressure_package

# 后台任务进度：task_id -> {state, pct, msg, result, error}
TASKS = {}
TASKS_LOCK = threading.Lock()


def task_set(tid, **kw):
    with TASKS_LOCK:
        if tid in TASKS:
            TASKS[tid].update(kw)


def task_progress(tid, lo, hi):
    def setp(frac):
        task_set(tid, pct=round(lo + (hi - lo) * frac))
    return setp

# 打包exe后：APP_DIR 指向 exe 内的临时解压目录（内置资源），
# USER_DIR 指向 exe 所在目录（用户数据，持久化，不随 exe 重建）。
FROZEN = getattr(sys, "frozen", False)
APP_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
USER_DIR = Path(sys.executable).resolve().parent if FROZEN else Path(__file__).resolve().parent
BASE = APP_DIR  # 兼容原有资源引用（assets/templates）


def env_path(name, default):
    raw = os.environ.get(name, "").strip()
    return Path(raw).expanduser() if raw else Path(default)


def is_under(path, root):
    try:
        path.resolve().relative_to(root.resolve())
        return True
    except (ValueError, OSError):
        return False


# 服务器部署时可只改环境变量，无需改代码：
# RT_TOOL_DATA_DIR / RT_TOOL_OUTPUT_DIR / RT_TOOL_DB_PATH / RT_TOOL_TEMPLATE
# RT_TOOL_HOST / RT_TOOL_PORT / RT_TOOL_API_BASE / RT_TOOL_SERVER_MODE
# RT_TOOL_IMPORT_ROOTS（可选，限制允许导入的服务器目录，多个用分号/冒号分隔）
DATA_DIR = env_path("RT_TOOL_DATA_DIR", USER_DIR / "data")
OUTPUT_DIR = env_path("RT_TOOL_OUTPUT_DIR", USER_DIR / "output")
TEMPLATE_PATH = env_path("RT_TOOL_TEMPLATE", APP_DIR / "assets" / "template.xlsm")
DB_PATH = env_path("RT_TOOL_DB_PATH", DATA_DIR / "app.db")
HOST = os.environ.get("RT_TOOL_HOST", "127.0.0.1")
PORT = int(os.environ.get("RT_TOOL_PORT", "8765"))
API_BASE = os.environ.get("RT_TOOL_API_BASE", "").rstrip("/")
SERVER_MODE = os.environ.get("RT_TOOL_SERVER_MODE", "").strip().lower() in {"1", "true", "yes"}
IMPORT_ROOTS = [Path(p).expanduser() for p in (os.environ.get("RT_TOOL_IMPORT_ROOTS") or "").split(os.pathsep) if p.strip()]

DATA_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

app = Flask(__name__, template_folder=str(APP_DIR / "templates"), static_folder=str(APP_DIR / "static"))
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024 * 1024


@app.errorhandler(Exception)
def api_error_json(e):
    """所有 /api/* 一律返回 JSON。

    之前后端抛异常时 Flask 返回 HTML 500，前端 x.json() 直接抛错且无 catch，
    界面就永久停在「导入中…」。这里统一兜底成 JSON，前端一定能拿到 error。
    """
    if request.path.startswith("/api/"):
        if isinstance(e, HTTPException):
            return jsonify(ok=False, error=e.description or e.name), e.code
        app.logger.exception("API 内部错误：%s", request.path)
        return jsonify(ok=False, error="服务器内部错误：%s" % e), 500
    if isinstance(e, HTTPException):
        return e
    raise e

# RT委托设置 行号（与 VBA 常量一致）
SETTING_ROWS = {
    "project": 3, "client": 4, "pipe": 5, "equip": 6, "order": 7,
    "std": 8, "tech": 9, "site": 10, "time": 11, "part": 12,
    "pos": 13, "heat": 14, "surf": 15, "prefix": 16, "contact": 17,
    "phone": 18, "owner": 19, "date": 20, "type": 21, "dir": 22,
}

# 焊缝信息 列号（与 VBA 常量一致；注意二次编号是 AD=30，不是 AE）
WELD_COLS = {
    "line": 4, "unit": 5, "weld_no": 7, "spec": 10, "mat": 12,
    "ratio": 14, "heat": 15, "welder": 16, "welder2": 17,
    "method": 20, "rt1": 25, "rt2": 30, "note": 38,
    "detect_time": 39, "groove": 41, "level": 42,
}

# 表头文字 -> 内部列号。导入时按表头名建立映射，精简模板与原 47 列数据库通用。
# 注意「备注」出现两次，这里只取第一次（AL=38），第二个（AU=47）无代码使用。
CANON_HEADER = {
    "平面图号": 1, "图号": 2, "生成号": 3, "管线号": 4,
    "管线号+等级（持更）/单线号": 4,
    "管线号+等级（持更）": 5, "管道等级（持更）": 6, "焊口号": 7,
    "是否为固定口": 8, "管工": 9, "外径X壁厚": 10, "吋径": 11, "材质": 12,
    "焊接类型": 13, "探伤比例": 14, "是否需要热处理（Y/S）": 15,
    "日报焊工": 16, "焊工辅助列": 17, "焊接日期": 18, "焊接位置": 19,
    "焊接方法": 20, "焊材牌号": 21, "预制/安装": 22, "施工队伍": 23,
    "返修": 24, "一次RT委托单编号": 25, "一次委托检测结果": 26,
    "是否委托": 27, "焊接日期-日": 28, "实际预热温度": 29, "委托时间": 30,
    "二次RT委托单编号": 31, "二次委托检测结果": 32, "非RT检测方法": 33,
    "非RT检测委托单号": 34, "非RT检测委托时间": 35, "热处理委托": 36,
    "硬度委托": 37, "备注": 38, "检测时机": 39, "检测方法": 40,
    "坡口形式": 41, "合格等级": 42, "热处理报告编号": 43, "页码": 44,
    "涂漆代号": 45, "保温代号": 46,
    # 试压包资料需要的列（接在精简模板 AE「页码」之后，AF~AT）
    "试压包编号": 48, "系统编号": 49, "系统名称": 50,
    "试压包设计压力": 51, "设计压力": 51, "试压介质": 52, "试验压力": 53,
    "吹扫": 54, "清洗": 55, "试压包类型": 56,
    "管线设计温度": 57, "管线设计压力": 58, "管道级别": 59,
    "操作介质": 60, "泄漏性试验": 61, "P&ID图号": 62, "单线号": 63,
}

PAYLOAD_COLS = max(CANON_HEADER.values())

# 精简录入模板保留的列（内部列号），27 个在用列 + 用户指定保留的 2/9/19/21/44
SLIM_COLS = [
    2, 3, 4, 5, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18,
    19, 20, 21, 22, 25, 26, 27, 30, 31, 32, 38, 39, 40, 41, 42, 44,
] + list(range(48, PAYLOAD_COLS + 1))

ROW0 = 17
ROWMIN = 20
ROWCAP = 40
ROWLAST = 56


# ------------------------------ 数据库 ------------------------------

def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


# 3503 标准表表头字段：作为可保存的设置项（不依赖 Excel「RT委托设置」表）
SHT_SETTINGS = {
    "supervisor": "监理单位",
    "builder": "施工单位",
    "level": "管道级别",
    "area": "区号",
    "category": "检测类别号",
}


def init_db():
    with db() as conn:
        conn.execute("""CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY, label TEXT, value TEXT)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS welds (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            src_row INTEGER UNIQUE,
            line TEXT, unit TEXT, weld_no TEXT,
            rt1 TEXT, rt2 TEXT,
            spec TEXT, mat TEXT, ratio TEXT, heat TEXT,
            welder TEXT, welder2 TEXT, method TEXT,
            note TEXT, detect_time TEXT, groove TEXT, level TEXT,
            payload TEXT)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS generations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at TEXT, codes TEXT, count INTEGER,
            xlsx TEXT, pdf TEXT)""")
    seed_settings_from_template()
    # 确保 3503 表头字段在 settings 表里存在（可保存，不随导入覆盖）
    with db() as conn:
        for key, label in SHT_SETTINGS.items():
            conn.execute("INSERT OR IGNORE INTO settings(key,label,value) VALUES(?,?,?)", (key, label, ""))

def seed_settings_from_template():
    with db() as conn:
        if conn.execute("SELECT COUNT(*) FROM settings").fetchone()[0]:
            return
    if not TEMPLATE_PATH.exists():
        return
    wb = load_workbook(TEMPLATE_PATH, data_only=True, keep_vba=False)
    ws = wb["RT委托设置"]
    rows = []
    for key, r in SETTING_ROWS.items():
        label = nz(ws.cell(r, 1).value) or key
        value = cell_text(ws.cell(r, 2).value)
        rows.append((key, label, value))
    with db() as conn:
        conn.executemany("INSERT OR REPLACE INTO settings(key,label,value) VALUES(?,?,?)", rows)


def cell_text(v):
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    return str(v).strip()


def nz(v):
    return "" if v is None else str(v).strip()


# ------------------------------ VBA 辅助函数移植 ------------------------------

def num_or_txt(v):
    s = nz(v)
    if not s:
        return ""
    try:
        return float(s)
    except ValueError:
        return s


def pct_txt(v):
    if v is None:
        return ""
    if isinstance(v, str):
        s = v.strip()
        if not s:
            return ""
        try:
            d = float(s.rstrip("%"))
            if s.endswith("%"):
                return s
        except ValueError:
            return s
    else:
        try:
            d = float(v)
        except (TypeError, ValueError):
            return nz(v)
    if 0 < d <= 1:
        d *= 100
    if abs(d - int(d)) < 0.0001:
        return str(int(d)) + "%"
    return f"{d:.1f}%"


def add_lst(lst, v):
    v = nz(v)
    if v and v not in lst:
        lst.append(v)


def lst(items, sep):
    return sep.join(items)


def mark_opt(opts, sel, mark="√", sep="  ", tail=""):
    sel = nz(sel)
    if "√" in sel or "□" in sel or "R" in sel:
        return sel.strip()
    out = ""
    hit = False
    for o in opts:
        if not hit and sel and o.lower() in sel.lower():
            out += mark + o + sep
            hit = True
        else:
            out += "□" + o + sep
    if tail:
        out += tail
    return out.strip()


def parse_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = nz(v)
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    if re.fullmatch(r"\d{5}(\.\d+)?", s):
        try:
            return (dt.date(1899, 12, 30) + dt.timedelta(days=float(s)))
        except ValueError:
            return None
    return None


def date_txt(v):
    d = parse_date(v)
    if d:
        return f"{d.year}年 {d.month} 月 {d.day} 日"
    return nz(v) or date_txt(dt.date.today())


def safe_name(s, used):
    t = re.sub(r'[\\/\*\[\]:\'"?<>|]', "-", nz(s))[:25] or "未命名"
    base = t
    k = 1
    while t in used:
        k += 1
        t = f"{base}({k})"
    used.add(t)
    return t


def delete_rows_keep_merges(ws, start, amount):
    """openpyxl 的 delete_rows 不修正合并区域与行高，这里手动搬运。"""
    merges = [str(r) for r in ws.merged_cells.ranges]
    heights = {i: ws.row_dimensions[i].height
               for i in range(1, ws.max_row + 1)
               if ws.row_dimensions[i].height is not None}
    for rng in merges:
        ws.unmerge_cells(rng)
    ws.delete_rows(start, amount)
    end = start + amount - 1
    for rng in merges:
        c1, r1, c2, r2 = range_boundaries(rng)
        if r2 < start:
            nr1, nr2 = r1, r2
        elif r1 > end:
            nr1, nr2 = r1 - amount, r2 - amount
        else:
            continue
        ws.merge_cells(start_row=nr1, start_column=c1, end_row=nr2, end_column=c2)
    for r, h in heights.items():
        if r < start:
            ws.row_dimensions[r].height = h
        elif r > end:
            ws.row_dimensions[r - amount].height = h


# ------------------------------ 读取源表 ------------------------------

def last_weld_row(ws, first_data_row=3, col_of=None, grid=None):
    """找最后一条有数据的行。grid 为一次性批量读入的内存元组，避免逐格 ws.cell()。"""
    if col_of is None:
        col_of = lambda n: n
    if grid is None:
        grid = list(ws.iter_rows(values_only=True))
    def col_last(c):
        cc = col_of(c)
        for r in range(len(grid), first_data_row - 1, -1):
            row = grid[r - 1]
            if cc <= len(row) and nz(row[cc - 1]):
                return r
        return first_data_row - 1
    return max(col_last(c) for c in (4, 7, 16, 30, 10))


def read_settings(wb):
    if "RT委托设置" not in wb.sheetnames:
        return {}
    ws = wb["RT委托设置"]
    out = {}
    for key, r in SETTING_ROWS.items():
        out[key] = cell_text(ws.cell(r, 2).value)
    return out


def read_welds(wb):
    if "焊缝信息" not in wb.sheetnames:
        raise ValueError("工作簿中缺少「焊缝信息」工作表")
    ws = wb["焊缝信息"]
    # 一次性批量读入内存（近 7000 行 x 47 列）。逐格 ws.cell() 会产生约 45 万次
    # 调用，实测 2.6s；iter_rows(values_only=True) 只需 ~0.1s，这是导入慢的主因。
    grid = list(ws.iter_rows(values_only=True))
    def cell_rc(r, c):
        if r < 1 or r > len(grid) or c < 1 or c > len(grid[r - 1]):
            return None
        return grid[r - 1][c - 1]

    # 兼容表头在第 1 行（独立模板）或第 2 行（原数据库）的情况。
    header_row = None
    for r in range(1, min(6, len(grid)) + 1):
        row = grid[r - 1]
        if any(nz(row[c - 1]) == "焊口号" for c in range(1, min(len(row), PAYLOAD_COLS) + 1)):
            header_row = r
            break
    first_data_row = (header_row + 1) if header_row else 3
    # 表头名 -> 实际列号：精简模板列变少/错位也能正确读；读不到则回退到原固定列号。
    colmap = {}
    if header_row:
        for c in range(1, len(grid[header_row - 1]) + 1):
            name = nz(grid[header_row - 1][c - 1])
            if name in CANON_HEADER:
                n = CANON_HEADER[name]
                colmap.setdefault(n, c)
                # D 列「管线号+等级（持更）」已并入 C 列，合并表头同时承载 c4/c5
                if name == "管线号+等级（持更）/单线号":
                    colmap.setdefault(5, c)
        # AV 列「单线号」已删除，留空由软件按管线号/页码自动生成
        colmap.setdefault(63, 0)
    def col_of(n):
        # 有表头时严格按表头名取列：未映射的内部列一律留空，避免删列后回退到固定列号串列
        if header_row:
            return colmap.get(n, 0)
        return colmap.get(n, n)
    # 预热温度防串列：原 VBA 模板 AC(29) 是「实际预热温度」，但用户精简数据库把
    # AC(29) 用作「检测方法」（值如 RT / 目视）。若该列表头并非「实际预热温度」，
    # c29 一律留空，避免把检测方法写进 J415-1 的「实际预热温度℃」列。
    c29_actual = col_of(29)
    c29_header = nz(cell_rc(header_row, c29_actual)) if header_row else ""
    has_preheat = (not header_row) or (not c29_header) or (c29_header == "实际预热温度")
    last = last_weld_row(None, first_data_row, col_of, grid=grid)
    rows = []
    for r in range(first_data_row, last + 1):
        def val(n):
            return cell_text(cell_rc(r, col_of(n)))
        rec = {"src_row": r}
        for key, c in WELD_COLS.items():
            rec[key] = val(c)
        # 二次 RT 编号兼容：内部按 c30 取，表格里可能填在表头为「二次RT委托单编号」的 c31。
        # 若 c30 空则回退到 c31，保证在 Excel 里按表头填写就能读到。
        rec["rt2"] = val(30) or val(31)
        payload = {f"c{c}": val(c) for c in range(1, PAYLOAD_COLS + 1)}
        if not has_preheat:
            payload["c29"] = ""
        if not payload["c30"]:
            payload["c30"] = payload["c31"]
        rec["payload"] = json.dumps(payload, ensure_ascii=False)
        rows.append(rec)
    return rows


def get_settings():
    with db() as conn:
        return {r["key"]: r["value"] for r in conn.execute("SELECT key,value FROM settings")}


def get_settings_full():
    with db() as conn:
        return [dict(r) for r in conn.execute("SELECT key,label,value FROM settings ORDER BY key")]


# ------------------------------ 页面与接口 ------------------------------

@app.route("/")
def index():
    return render_template("index.html", api_base=API_BASE, server_mode=SERVER_MODE)


@app.get("/welder-qual")
def welder_qual_page():
    """焊工资质适用范围查询工具（自包含单页，作为软件内的一个功能模块）。"""
    return render_template("welder_qual.html")


# 常用钢材牌号 -> TSG Z6002-2026 母材类别（表 A-2）
_STEEL_TO_FE = {
    "20": "FeI", "20#": "FeI", "10": "FeI", "10#": "FeI", "Q235": "FeI", "Q235B": "FeI",
    "L245": "FeI", "L210": "FeI",
    "Q345": "FeII", "Q345B": "FeII", "16MN": "FeII", "15CRMOR": "FeII", "12CR1MOV": "FeII",
    "L360": "FeII", "L415": "FeII",
    "12CR5MO": "FeIII", "1CR5MO": "FeIII", "12CR13": "FeIII", "410": "FeIII",
    "304": "FeIV", "06CR19NI10": "FeIV", "316L": "FeIV", "022CR17NI12MO2": "FeIV",
    "2205": "FeIV", "321": "FeIV",
}


def _steel_fe(mat):
    """把材质牌号映射为资格工具使用的 Fe 类别；无法识别返回空串（不校验）。"""
    if not mat:
        return ""
    key = str(mat).strip().upper().replace(" ", "")
    if key.startswith("FE"):
        return key[:4] if key[:4] in {"FeI", "FeII", "FeIII", "FeIV"} else ""
    return _STEEL_TO_FE.get(key, "")


def _spec_dt(spec):
    """从 'φ45*5' / '45x5' / 'Φ45×5' 解析出 (外径, 壁厚)。"""
    m = re.search(r"([\d.]+)\s*[x*×X]\s*([\d.]+)", str(spec or ""))
    if not m:
        return None, None
    try:
        return float(m.group(1)), float(m.group(2))
    except ValueError:
        return None, None


@app.get("/api/weld-qual-data")
def api_weld_qual_data():
    """供资质工具联动：把焊口台账的焊工/规格/材质/位置等参数聚合输出。"""
    rows = []
    try:
        with db() as conn:
            for r in conn.execute(
                "SELECT line, unit, weld_no, welder, welder2, spec, mat, method, payload "
                "FROM welds ORDER BY line, weld_no"
            ):
                d = dict(r)
                pos = ""
                try:
                    pl = json.loads(d.get("payload") or "{}")
                    pos = str(pl.get("c19") or "").strip()
                except Exception:
                    pass
                D, T = _spec_dt(d.get("spec"))
                welder = (d.get("welder") or d.get("welder2") or "").strip()
                rows.append({
                    "line": d.get("line") or "", "unit": d.get("unit") or "",
                    "weld_no": d.get("weld_no") or "", "welder": welder,
                    "spec": d.get("spec") or "", "mat": d.get("mat") or "",
                    "method": d.get("method") or "", "position": pos,
                    "D": D, "T": T, "fe": _steel_fe(d.get("mat")),
                })
    except Exception as e:
        return jsonify(ok=False, error=str(e)), 500
    welders = sorted({r["welder"] for r in rows if r["welder"]})
    return jsonify(ok=True, welders=welders, welds=rows)


@app.get("/api/health")
def api_health():
    """服务器部署健康检查：反向代理/监控可直接探活。"""
    try:
        with db() as conn:
            welds = conn.execute("SELECT COUNT(*) FROM welds").fetchone()[0]
    except Exception:
        welds = -1
    return jsonify(ok=True, service="rt-tool", version="1.0",
                   time=dt.datetime.now().isoformat(timespec="seconds"),
                   host=HOST, port=PORT, api_base=API_BASE,
                   server_mode=SERVER_MODE, weld_count=welds)


@app.get("/api/capabilities")
def api_capabilities():
    """ capabilities 接口：前端/外部系统据此判断当前环境的导出能力。"""
    is_win = platform.system().lower() == "windows"
    com_ready = is_win and importlib.util.find_spec("win32com") is not None
    lo_ready = bool(shutil.which("libreoffice") or shutil.which("soffice"))
    backend = "office_com" if com_ready else ("libreoffice" if lo_ready else "none")
    return jsonify(
        ok=True, api_version="1.0", os=platform.system(), mode="server" if SERVER_MODE else "local",
        api_base=API_BASE,
        office_com=com_ready, libreoffice=lo_ready,
        implemented_backend="office_com" if com_ready else "none",
        linux_ready=lo_ready,
        backend=backend,
        endpoints=[
            "/api/health", "/api/capabilities", "/api/import", "/api/source", "/api/sync",
            "/api/template", "/api/settings", "/api/welds", "/api/welds/assign",
            "/api/source/sync-codes", "/api/source/download",
            "/api/welds/clear", "/api/codes", "/api/task/<tid>", "/api/generate",
            "/api/gens", "/api/report-options", "/api/weld-record", "/api/reports",
            "/api/sht-generate", "/api/history", "/api/download/<name>",
            "/welder-qual", "/api/weld-qual-data",
            "/api/pkg/tables", "/api/pkg/tables/<table>", "/api/pkg/import-reference",
            "/api/pkg/generate", "/api/pkg/packages", "/api/pkg/browse",
        ],
    )


SOURCE_FILE = DATA_DIR / "source.json"
LAST_UPLOAD_NAME = DATA_DIR / "last_upload_name.txt"


def last_upload_path():
    """「选择文件」上传时保留的副本，供下载回填编号后的数据库。"""
    hits = sorted(DATA_DIR.glob("last_upload.*"), key=lambda p: p.stat().st_mtime, reverse=True)
    return hits[0] if hits else None


def clear_source():
    try:
        SOURCE_FILE.unlink()
    except FileNotFoundError:
        pass


def remember_source(path, upload=False):
    """记住源文件路径，供手动同步使用（上传的临时文件不记）。"""
    try:
        if upload or not path:
            return
        info = {"path": str(path), "mtime": Path(path).stat().st_mtime,
                "synced_at": dt.datetime.now().isoformat(timespec="seconds")}
        SOURCE_FILE.write_text(json.dumps(info, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def source_info():
    try:
        if not SOURCE_FILE.exists():
            return None
        info = json.loads(SOURCE_FILE.read_text(encoding="utf-8"))
        p = Path(info.get("path", ""))
        info["exists"] = p.exists()
        if p.exists():
            info["changed"] = p.stat().st_mtime > info.get("mtime", 0) + 1
        return info
    except Exception:
        return None


_SKIP_DIRS = {"appdata", "windows", "program files", "program files (x86)",
              "programdata", "node_modules", ".git", "__pycache__", "$recycle.bin",
              "system volume information", ".workbuddy", "site-packages"}


def _candidate_roots():
    """上传文件拿不到完整路径时，在本机常见目录里按文件名+大小+修改时间反查真实路径。"""
    roots = []

    def add(p):
        try:
            q = Path(p).expanduser()
            if q.is_dir():
                roots.append(q)
        except (OSError, ValueError):
            pass

    home = Path.home()
    for sub in ("Desktop", "Documents", "Downloads"):
        add(home / sub)
    add(home / "WorkBuddy")
    up = os.environ.get("USERPROFILE", "")
    if up:
        for sub in ("Desktop", "Documents", "Downloads"):
            add(Path(up) / sub)
    for letter in "CDEFG":
        for sub in ("四川泸天化", "my", "Dowload", "Download", "测试软件", "工作", "文档"):
            add(Path(letter + ":/") / sub)
    for r in IMPORT_ROOTS:
        add(r)
    info = source_info()
    if info and info.get("path"):
        add(Path(info["path"]).parent)
    seen, out = set(), []
    for r in roots:
        try:
            k = str(r.resolve()).lower()
        except OSError:
            continue
        if k not in seen:
            seen.add(k)
            out.append(r)
    return out


def _writable_file(p):
    """Excel/WPS 正打开的文件会被锁住，回写会失败；优先绑定可写的那一份。"""
    try:
        with open(p, "r+b"):
            return True
    except OSError:
        return False


def resolve_local_path(name, size=None, mtime_ms=0):
    """按浏览器上传的文件名/大小/最后修改时间定位本机原文件，返回完整路径或 None。"""
    if not name:
        return None
    target = Path(name).name.lower()
    want_size = int(size) if size else None
    want_mtime = float(mtime_ms) / 1000.0 if mtime_ms else 0.0
    data_dir = str(DATA_DIR.resolve()).lower()
    home = str(Path.home().resolve()).lower()
    hits = []
    scanned = 0
    for root in _candidate_roots():
        for cur, dirs, files in os.walk(root, topdown=True):
            dirs[:] = [d for d in dirs if d.lower() not in _SKIP_DIRS]
            scanned += len(files)
            if scanned > 250000:
                break
            for fn in files:
                if fn.lower() != target or fn.startswith("~$"):
                    continue
                full = Path(cur) / fn
                low = str(full.resolve()).lower()
                if data_dir in low or "\\build\\" in low or "/build/" in low:
                    continue
                try:
                    st = full.stat()
                except OSError:
                    continue
                size_ok = want_size is None or st.st_size == want_size
                mtime_ok = not want_mtime or abs(st.st_mtime - want_mtime) <= 2.0
                if low.startswith(home + "\\desktop") or low.startswith(home + "/desktop"):
                    priority = 4
                elif "documents" in low or "downloads" in low:
                    priority = 3
                else:
                    priority = 1
                hits.append((int(size_ok and mtime_ok), int(size_ok),
                             int(_writable_file(full)), priority,
                             st.st_mtime, str(full)))
            if scanned > 250000:
                break
        if scanned > 250000:
            break
    if not hits:
        return None
    hits.sort(reverse=True)
    return hits[0][5]


def sync_codes_to_source(path=None):
    """把软件台账里的 RT 编号回写 Excel 源文件（不破坏 VBA/公式/外部链接）。"""
    explicit = bool(path)
    if path is None:
        info = source_info()
        if not info or not info.get("exists"):
            return {"ok": False, "error": "未记录源文件完整路径，无法回写 Excel；请用「浏览本机文件」或「文件路径」导入"}
        path = info["path"]
    if not Path(path).exists():
        return {"ok": False, "error": "源文件已不存在，无法回写"}
    with db() as conn:
        rows = conn.execute("SELECT src_row, rt1, rt2 FROM welds").fetchall()
    updates = {int(r["src_row"]): {"rt1": r["rt1"] or "", "rt2": r["rt2"] or ""} for r in rows}
    try:
        changed, cols = source_sync.write_codes(path, updates)
        if not explicit:
            remember_source(path)
        return {"ok": True, "changed": changed, "path": str(path), "cols": cols}
    except Exception as e:
        return {"ok": False, "error": str(e), "path": str(path)}


def apply_import(path, keep_manual=False):
    """读取工作簿并覆盖台账。keep_manual=True 时保留软件内已分配的编号与备注。"""
    t0 = time.time()
    wb = load_workbook(path, data_only=True, keep_vba=False)
    settings = read_settings(wb)
    welds = read_welds(wb)
    if keep_manual:
        with db() as conn:
            old = {r["src_row"]: dict(r) for r in conn.execute("SELECT * FROM welds")}
        for w in welds:
            o = old.get(w["src_row"])
            if not o:
                continue
            for k in ("rt1", "rt2", "note"):
                if o.get(k):
                    w[k] = o[k]
            try:
                op = json.loads(o.get("payload") or "{}")
                np = json.loads(w["payload"])
                for k in ("c25", "c30", "c31", "c38"):
                    if op.get(k) and not np.get(k):
                        np[k] = op[k]
                w["payload"] = json.dumps(np, ensure_ascii=False)
            except Exception:
                pass
    with db() as conn:
        for key, val in settings.items():
            conn.execute("UPDATE settings SET value=? WHERE key=?", (val, key))
        conn.execute("DELETE FROM welds")
        conn.executemany("""INSERT INTO welds
            (src_row,line,unit,weld_no,rt1,rt2,spec,mat,ratio,heat,
             welder,welder2,method,note,detect_time,groove,level,payload)
            VALUES(:src_row,:line,:unit,:weld_no,:rt1,:rt2,:spec,:mat,:ratio,:heat,
                   :welder,:welder2,:method,:note,:detect_time,:groove,:level,:payload)""", welds)
    count = len(welds)
    codes = sorted({w["rt1"] for w in welds if w["rt1"]} |
                   {w["rt2"] for w in welds if w["rt2"]})
    # 参数表直接从本软件自己的焊缝台账生成，不再依赖别人的宏工作簿。
    try:
        auto_fill_from_welds(keep_manual=True)
    except Exception as e:
        app.logger.warning("自动生成试压包参数表失败：%s", e)
    app.logger.info("导入完成：%s，%d 条焊口，耗时 %.2fs", path, count, time.time() - t0)
    return count, codes


@app.post("/api/import")
def api_import():
    f = request.files.get("file")
    path = nz(request.form.get("path"))
    # 默认保留软件内已分配的 RT 编号和备注，避免重新导入把人工成果冲掉。
    keep_manual = request.form.get("keep_manual", "1").strip().lower() not in ("0", "false", "no")
    tmp = None
    orig_name = ""
    resolved = None
    if f and f.filename:
        suffix = Path(f.filename).suffix or ".xlsm"
        for old in DATA_DIR.glob("last_upload.*"):
            try:
                old.unlink()
            except OSError:
                pass
        tmp = DATA_DIR / ("last_upload" + suffix)
        f.save(tmp)
        path = str(tmp)
        orig_name = Path(f.filename).name
        try:
            mtime_ms = float(request.form.get("file_mtime") or 0)
        except (TypeError, ValueError):
            mtime_ms = 0
        resolved = resolve_local_path(orig_name, tmp.stat().st_size, mtime_ms)
    if not path or not Path(path).exists():
        return jsonify(ok=False, error="文件不存在，请选择有效的 xlsm/xlsx 文件"), 400
    if IMPORT_ROOTS and not f:
        try:
            allowed = any(is_under(Path(path), root) for root in IMPORT_ROOTS)
        except Exception:
            allowed = False
        if not allowed:
            return jsonify(ok=False, error="文件路径不在服务器允许的导入目录内"), 400
    try:
        count, codes = apply_import(path, keep_manual=keep_manual)
        if orig_name:
            if resolved:
                # 按文件名+大小+修改时间反查到本机原文件：直接绑定，设编号时写入真实 Excel
                remember_source(resolved)
                return jsonify(ok=True, weld_count=count, codes=codes, upload=True,
                               orig_name=orig_name, source_path=str(resolved), bound=True)
            clear_source()
            LAST_UPLOAD_NAME.write_text(orig_name, encoding="utf-8")
            return jsonify(ok=True, weld_count=count, codes=codes, upload=True,
                           orig_name=orig_name, source_path=None, bound=False)
        remember_source(path)
        return jsonify(ok=True, weld_count=count, codes=codes, upload=False,
                       orig_name=Path(path).name, source_path=str(path), bound=True)
    except Exception as e:
        return jsonify(ok=False, error=str(e)), 400


@app.get("/api/source")
def api_source():
    info = source_info()
    up = last_upload_path()
    return jsonify(ok=True, source=info,
                   upload_name=LAST_UPLOAD_NAME.read_text(encoding="utf-8").strip() if LAST_UPLOAD_NAME.exists() else "",
                   has_upload=bool(up))


@app.post("/api/source/sync-codes")
def api_source_sync_codes():
    return jsonify(sync_codes_to_source())


@app.get("/api/source/download")
def api_source_download():
    up = last_upload_path()
    if not up:
        return "没有可下载的上传副本", 404
    sync_codes_to_source(up)
    name = LAST_UPLOAD_NAME.read_text(encoding="utf-8").strip() if LAST_UPLOAD_NAME.exists() else up.name
    return send_file(up, as_attachment=True, download_name=name)


@app.post("/api/sync")
def api_sync():
    info = source_info()
    if not info or not info.get("exists"):
        return jsonify(ok=False, error="尚未导入文件路径，请先用「文件路径」导入一次"), 400
    if IMPORT_ROOTS and not any(is_under(Path(info["path"]), root) for root in IMPORT_ROOTS):
        return jsonify(ok=False, error="源文件路径不在服务器允许的导入目录内"), 400
    try:
        count, codes = apply_import(info["path"], keep_manual=True)
        remember_source(info["path"])
        return jsonify(ok=True, weld_count=count, codes=codes)
    except Exception as e:
        return jsonify(ok=False, error=str(e)), 400


@app.get("/api/template")
def api_template():
    p = BASE / "assets" / "焊接数据库模板.xlsm"
    if not p.exists():
        return "模板不存在", 404
    return send_file(p, as_attachment=True, download_name="焊接数据库模板.xlsm")


@app.get("/api/settings")
def api_settings_get():
    return jsonify(ok=True, settings=get_settings_full())


@app.post("/api/settings")
def api_settings_post():
    data = request.get_json(force=True)
    allowed = set(SETTING_ROWS) | set(SHT_SETTINGS)
    with db() as conn:
        for key, val in data.items():
            if key in allowed:
                conn.execute("UPDATE settings SET value=? WHERE key=?", (cell_text(val), key))
    return jsonify(ok=True)


def _weld_stats(rows, code_field):
    """按当前筛选结果计算质量统计卡片。检测结果在 payload 的 c26(一次)/c32(二次)。"""
    total = len(rows)
    delegated = 0
    checked = pass_n = fail_n = 0
    for r in rows:
        if str(r.get(code_field) or "").strip():
            delegated += 1
        try:
            p = json.loads(r.get("payload") or "{}")
        except Exception:
            p = {}
        res = p.get("c32") if code_field == "rt2" else p.get("c26")
        res = str(res or "").strip()
        if not res:
            continue
        checked += 1
        if "不合格" in res or "返修" in res:
            fail_n += 1
        elif "合格" in res or "OK" in res.upper():
            pass_n += 1
    return {
        "total": total,
        "delegated": delegated,
        "checked": checked,
        "pass": pass_n,
        "fail": fail_n,
        "rate": f"{pass_n / checked * 100:.1f}%" if checked else "—",
    }


@app.get("/api/welds")
def api_welds():
    typ = request.args.get("type", "一次")
    code_field = "rt2" if "二" in typ else "rt1"
    line = request.args.get("line", "").strip()
    code = request.args.get("code", "").strip()
    delegated = request.args.get("delegated", "")
    sql = "SELECT * FROM welds WHERE 1=1"
    args = []
    if line:
        sql += " AND line LIKE ?"
        args.append(f"%{line}%")
    if code:
        sql += f" AND {code_field} LIKE ?"
        args.append(f"%{code}%")
    if delegated == "1":
        sql += f" AND {code_field} <> ''"
    elif delegated == "0":
        sql += f" AND {code_field} = ''"
    for col in ("welder", "spec", "mat", "ratio", "method"):
        val = request.args.get(col, "").strip()
        if val:
            sql += f" AND {col} LIKE ?"
            args.append(f"%{val}%")
    sql += " ORDER BY src_row"
    with db() as conn:
        rows = [dict(r) for r in conn.execute(sql, args)]
    return jsonify(ok=True, rows=rows, code_field=code_field, stats=_weld_stats(rows, code_field))


@app.post("/api/welds/assign")
def api_welds_assign():
    data = request.get_json(force=True)
    ids = data.get("ids") or []
    code = cell_text(data.get("code"))
    typ = data.get("type", "一次")
    field = "rt2" if "二" in typ else "rt1"
    if not ids:
        return jsonify(ok=False, error="未选择焊口"), 400
    with db() as conn:
        conn.executemany(f"UPDATE welds SET {field}=? WHERE id=?", [(code, int(i)) for i in ids])
    sync = sync_codes_to_source()
    return jsonify(ok=True, updated=len(ids), field=field, sync=sync)


@app.post("/api/welds/clear")
def api_welds_clear():
    data = request.get_json(force=True)
    ids = data.get("ids") or []
    typ = data.get("type", "一次")
    field = "rt2" if "二" in typ else "rt1"
    with db() as conn:
        conn.executemany(f"UPDATE welds SET {field}='' WHERE id=?", [(int(i),) for i in ids])
    sync = sync_codes_to_source()
    return jsonify(ok=True, updated=len(ids), sync=sync)


@app.post("/api/codes")
def api_codes():
    data = request.get_json(force=True) or {}
    typ = data.get("type", "一次")
    field = "rt2" if "二" in typ else "rt1"
    with db() as conn:
        codes = [r[0] for r in conn.execute(
            f"SELECT DISTINCT {field} FROM welds WHERE {field} <> '' ORDER BY {field}")]
    return jsonify(ok=True, codes=codes, code_field=field)


# ------------------------------ 委托单生成 ------------------------------

def fill_one(ws, code, code_field, settings, welds):
    rows = [w for w in welds if w[code_field] == code]
    n = len(rows)
    if n == 0:
        return 0
    if n > ROWCAP:
        return -1

    spec_l, mat_l, lvl_l, rat_l, met_l = [], [], [], [], []
    groove_txt = ""
    heat_yes = serv_yes = False
    for w in rows:
        add_lst(spec_l, w["spec"])
        add_lst(mat_l, w["mat"])
        add_lst(lvl_l, w["level"])
        add_lst(rat_l, pct_txt(w["ratio"]))
        m = nz(w["method"])
        if "GTAW" in m.upper() and "SMAW" in m.upper():
            m = "SMAW+GTAW"
        add_lst(met_l, m)
        if not groove_txt:
            groove_txt = nz(w["groove"])
        if "Y" in nz(w["heat"]).upper():
            heat_yes = True
        if "在役" in nz(w["detect_time"]):
            serv_yes = True

    keep_rows = max(n, ROWMIN)
    if keep_rows < ROWCAP:
        delete_rows_keep_merges(ws, ROW0 + keep_rows, ROWLAST - (ROW0 + keep_rows) + 1)
    f1 = ROW0 + keep_rows
    f2 = f1 + 1

    heat_txt = "热处理后" if heat_yes else (settings.get("heat") or "不需要热处理")
    time_txt = "在役检验" if serv_yes else (settings.get("time") or "焊后24小时")
    if not groove_txt:
        groove_txt = "V"
    if "型" not in groove_txt:
        groove_txt += "型"
    method_txt = lst(met_l, ",")
    if "GTAW" in method_txt.upper() and "SMAW" in method_txt.upper():
        method_txt = "SMAW+GTAW"

    def setv(addr, val):
        ws[addr] = val

    setv("A3", nz(settings.get("prefix")) + code)
    setv("D4", settings.get("project", ""))
    setv("K4", settings.get("client", ""))
    setv("D5", settings.get("pipe", ""))
    setv("K5", settings.get("equip", ""))
    setv("D6", settings.get("order", ""))
    setv("D7", settings.get("std", ""))
    setv("D8", lst(lvl_l, "、"))
    setv("K6", lst(spec_l, "/"))
    # Excel 会把单个 "100%" 字符串按单元格的百分比格式强制转成数字 1；openpyxl 不会。
    # 这里手动模拟该行为，保证与 VBA 在同格式单元格上的写入结果一致。
    if len(rat_l) == 1 and rat_l[0].endswith("%"):
        try:
            setv("K7", float(rat_l[0][:-1]) / 100)
        except ValueError:
            setv("K7", rat_l[0])
    else:
        setv("K7", lst(rat_l, "、"))
    setv("K8", settings.get("tech", ""))
    setv("D9", mark_opt(["现场", "曝光室", "厂房车间"], settings.get("site", "")))
    setv("K9", mark_opt(["焊接后", "焊后24小时", "在役检验"], time_txt, tail="□其他："))
    setv("E10", settings.get("part", ""))
    setv("N10", lst(mat_l, "、"))
    setv("E12", lst(spec_l, "、"))
    setv("I12", mark_opt(["V型", "U型"], groove_txt, sep=" "))
    setv("I13", mark_opt(["X型"], groove_txt, sep=" ", tail="□其他："))
    setv("N12", mark_opt(["SMAW+GTAW", "GTAW", "SMAW"], method_txt, sep="  ", tail="□其他："))
    setv("E14", mark_opt(["热处理前", "热处理后", "不需要热处理"], heat_txt, sep=" "))
    setv("I14", mark_opt(["焊缝及热影响区", "母材"], settings.get("pos", ""), sep="", tail=" □其他："))

    s = settings.get("surf", "")
    if "√" in s or "□" in s:
        i = s.find("|")
        if i < 0:
            i = s.find("\n")
        if i > 0:
            setv("N14", s[:i]); setv("N15", s[i + 1:])
        else:
            setv("N14", s); setv("N15", "")
    elif "打磨" in s:
        setv("N14", "√焊后外观检查合格"); setv("N15", "√打磨抛光")
    else:
        setv("N14", "√焊后外观检查合格"); setv("N15", "□打磨抛光")

    dr = ROW0
    for w in rows:
        ws.cell(dr, 1).value = dr - ROW0 + 1
        ws.cell(dr, 3).value = w["line"]
        ws.cell(dr, 6).value = w["unit"]
        ws.cell(dr, 7).value = num_or_txt(w["weld_no"])
        ws.cell(dr, 8).value = w["welder"] or w["welder2"]
        ws.cell(dr, 10).value = w["spec"]
        ws.cell(dr, 13).value = w["mat"]
        ws.cell(dr, 15).value = w["level"]
        ws.cell(dr, 16).value = w["note"]
        dr += 1

    for i in range(ROW0 + ROWMIN, ROW0 + n):
        ws.row_dimensions[i].height = 19

    ws.cell(f1, 4).value = settings.get("contact", "")
    ws.cell(f1, 10).value = num_or_txt(settings.get("phone", ""))
    ws.cell(f2, 4).value = settings.get("owner", "")
    ws.cell(f2, 10).value = date_txt(settings.get("date", ""))

    # Excel/VBA 在写入时由模板单元格带的格式；openpyxl 复制合并单元格时会丢部分格式，显式补回。
    for addr in ("K7", "L7", "M7", "N7", "O7", "P7"):
        ws[addr].number_format = "0%"
    for addr in ("H10", "H11", "H12", "G13", "H13", "H14", "G15", "H15"):
        ws[addr].number_format = "@"

    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:P{f2 + 4}"
    return n


def export_pdf(xlsx_path: Path, pdf_path: Path):
    """复用常驻 Excel 实例导出 PDF，避免每次启停进程导致的 6-13 秒延迟。"""
    return features.export_pdf_fast(xlsx_path, pdf_path)


# ------------------------------ 后台任务框架 ------------------------------

def start_task(fn):
    tid = uuid.uuid4().hex[:12]
    with TASKS_LOCK:
        TASKS[tid] = {"state": "running", "pct": 0, "msg": "准备中…",
                      "result": None, "error": None}

    def runner():
        def prog(pct, msg=None):
            kw = {"pct": int(pct)}
            if msg:
                kw["msg"] = msg
            task_set(tid, **kw)
        try:
            result = fn(prog)
            task_set(tid, state="done", pct=100, msg="完成", result=result)
        except Exception as e:
            task_set(tid, state="error", msg=str(e), error=str(e))

    threading.Thread(target=runner, daemon=True).start()
    return tid


@app.get("/api/task/<tid>")
def api_task(tid):
    with TASKS_LOCK:
        t = dict(TASKS.get(tid) or {})
    if not t:
        return jsonify(ok=False, error="任务不存在"), 404
    return jsonify(ok=True, **t)


# ------------------------------ RT 委托单生成 ------------------------------

def do_generate(prog, codes, data):
    settings = get_settings()
    want_pdf = data.get("pdf", True) is not False
    # 优先用生成区用户所选的委托类型；未传时回退到参数设置里的默认值
    typ = data.get("type") or settings.get("type", "一次")
    code_field = "rt2" if "二" in typ else "rt1"
    codes = [nz(c) for c in codes if nz(c)]
    if not codes:
        with db() as conn:
            codes = [r[0] for r in conn.execute(
                f"SELECT DISTINCT {code_field} FROM welds WHERE {code_field}<>'' ORDER BY {code_field}")]
    if not codes:
        raise ValueError("没有可生成的委托单编号，请先在台账里分配编号")

    prog(5, "读取焊口数据…")
    with db() as conn:
        welds = [dict(r) for r in conn.execute("SELECT * FROM welds")]

    prog(15, "加载委托单模板…")
    wb = load_workbook(TEMPLATE_PATH, keep_vba=False)
    tpl = wb["委托单底稿"]
    used = set()
    made = []
    skipped = []
    for i, code in enumerate(codes):
        sh = wb.copy_worksheet(tpl)
        sh.title = safe_name(code, used)
        sh.sheet_view.showGridLines = False
        n = fill_one(sh, code, code_field, settings, welds)
        if n < 0:
            skipped.append(code)
            wb.remove(sh)
        elif n == 0:
            wb.remove(sh)
        else:
            made.append({"code": code, "sheet": sh.title, "count": n})
        prog(15 + 30 * (i + 1) / len(codes), f"填充委托单 {i+1}/{len(codes)}…")
    if not made:
        raise ValueError("没有生成任何委托单，请检查编号与数据")
    for name in list(wb.sheetnames):
        if name not in {m["sheet"] for m in made}:
            wb.remove(wb[name])

    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    xlsx_name = f"RT委托单_{stamp}.xlsx"
    pdf_name = f"RT委托单_{stamp}.pdf"
    xlsx_path = OUTPUT_DIR / xlsx_name
    pdf_path = OUTPUT_DIR / pdf_name

    prog(50, "保存 Excel…")
    wb.save(xlsx_path)

    pdf_error = None
    if want_pdf:
        prog(58, "导出 PDF…")
        try:
            features.export_pdf_fast(xlsx_path, pdf_path)
        except Exception as e:
            pdf_error = str(e)
    pdf_ok = want_pdf and pdf_path.exists()

    with db() as conn:
        conn.execute(
            "INSERT INTO generations(created_at,codes,count,xlsx,pdf) VALUES(?,?,?,?,?)",
            (dt.datetime.now().isoformat(timespec="seconds"),
             json.dumps([m["code"] for m in made], ensure_ascii=False),
             len(made), xlsx_name, pdf_name if pdf_ok else ""),
        )
    prog(96, "收尾…")
    data_out = dict(ok=True, count=len(made), sheets=made, skipped=skipped,
                    xlsx=xlsx_name, pdf=pdf_name if pdf_ok else "",
                    pdf_error=pdf_error)
    return data_out


@app.post("/api/generate")
def api_generate():
    data = request.get_json(force=True) or {}
    codes = data.get("codes") or []
    if data.get("sync"):
        try:
            return jsonify(do_generate(lambda p, m=None: None, codes, data))
        except Exception as e:
            return jsonify(ok=False, error=str(e)), 400
    tid = start_task(lambda prog: do_generate(prog, codes, data))
    return jsonify(ok=True, task=tid)


# ------------------------------ 焊接记录 ------------------------------

@app.get("/api/gens")
def api_gens():
    with db() as conn:
        welds = [dict(r) for r in conn.execute("SELECT * FROM welds")]
    gens = []
    for w in welds:
        g = features.gen_no(w)
        if g and g not in gens:
            gens.append(g)
    return jsonify(ok=True, gens=gens)


@app.get("/api/report-options")
def api_report_options():
    """统计报表下拉选项：管线号 / 管线号+等级 / 生成号。"""
    with db() as conn:
        welds = [dict(r) for r in conn.execute("SELECT * FROM welds")]
    lines, line_grades, gens = [], [], []
    for w in welds:
        d = features.weld_cells(w)
        line = features.s(d.get(4))
        grade = features.s(d.get(5)) or line
        gen = features.gen_no(w)
        for v, arr in ((line, lines), (grade, line_grades), (gen, gens)):
            if v and v not in arr:
                arr.append(v)
    return jsonify(ok=True, lines=lines, line_grades=line_grades, gens=gens)


def do_weld_record(prog, lines, want_pdf=True):
    """按管线号生成焊接记录，一条管线一个 sheet；lines 为空或含 __all__ 表示全部。"""
    prog(5, "读取焊口数据…")
    with db() as conn:
        welds = [dict(r) for r in conn.execute("SELECT * FROM welds")]
    # 确定选中的管线号（用于文件命名/历史）
    all_lines = []
    for w in welds:
        ln = features.get_col(w, 4)
        if ln and ln not in all_lines:
            all_lines.append(ln)
    if not lines or "__all__" in lines:
        selected = all_lines
        label = "全部管线"
    else:
        wanted = set(lines)
        selected = [ln for ln in all_lines if ln in wanted]
        for ln in lines:
            if ln and ln not in selected and any(features.get_col(w, 4) == ln for w in welds):
                selected.append(ln)
        label = selected[0] if len(selected) == 1 else f"{len(selected)}条管线"
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    xlsx_name = f"焊接记录_{label}_{stamp}.xlsx"
    pdf_name = f"焊接记录_{label}_{stamp}.pdf"
    xlsx_path = OUTPUT_DIR / xlsx_name
    pdf_path = OUTPUT_DIR / pdf_name
    prog(15, "生成焊接记录…")
    settings = get_settings()
    info = features.build_weld_records(selected, welds, xlsx_path, settings=settings,
                                       progress=lambda f: prog(15 + 35 * f))
    pdf_error = None
    if want_pdf:
        prog(60, "导出 PDF…")
        try:
            features.export_pdf_fast(xlsx_path, pdf_path)
        except Exception as e:
            pdf_error = str(e)
    pdf_ok = want_pdf and pdf_path.exists()
    with db() as conn:
        conn.execute(
            "INSERT INTO generations(created_at,codes,count,xlsx,pdf) VALUES(?,?,?,?,?)",
            (dt.datetime.now().isoformat(timespec="seconds"),
             json.dumps(info["lines"], ensure_ascii=False), info["weld_count"],
             xlsx_name, pdf_name if pdf_ok else ""),
        )
    return dict(ok=True, xlsx=xlsx_name, pdf=pdf_name if pdf_ok else "",
                pdf_error=pdf_error, label=label, **info)


@app.post("/api/weld-record")
def api_weld_record():
    data = request.get_json(force=True) or {}
    lines = data.get("lines")
    if lines is None:
        single = nz(data.get("line") or data.get("gen"))
        lines = [single] if single else []
    lines = [nz(x) for x in lines if nz(x)]
    if not lines:
        return jsonify(ok=False, error="请选择管线号"), 400
    want_pdf = data.get("pdf", True) is not False
    tid = start_task(lambda prog: do_weld_record(prog, lines, want_pdf))
    return jsonify(ok=True, task=tid)


# ------------------------------ 统计报表 ------------------------------

def do_reports(prog, picks, want_pdf=True):
    prog(5, "读取焊口数据…")
    with db() as conn:
        welds = [dict(r) for r in conn.execute("SELECT * FROM welds")]
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    xlsx_name = f"统计报表_{stamp}.xlsx"
    pdf_name = f"统计报表_{stamp}.pdf"
    xlsx_path = OUTPUT_DIR / xlsx_name
    pdf_path = OUTPUT_DIR / pdf_name
    prog(15, "计算统计指标…")
    info = features.build_reports(welds, xlsx_path, picks=picks,
                                  progress=lambda f: prog(15 + 40 * f))
    pdf_error = None
    if want_pdf:
        prog(62, "导出 PDF…")
        try:
            features.export_pdf_fast(xlsx_path, pdf_path)
        except Exception as e:
            pdf_error = str(e)
    pdf_ok = want_pdf and pdf_path.exists()
    with db() as conn:
        conn.execute(
            "INSERT INTO generations(created_at,codes,count,xlsx,pdf) VALUES(?,?,?,?,?)",
            (dt.datetime.now().isoformat(timespec="seconds"),
             json.dumps(["统计报表"], ensure_ascii=False), info.get("sheets", 4),
             xlsx_name, pdf_name if pdf_ok else ""),
        )
    return dict(ok=True, xlsx=xlsx_name, pdf=pdf_name if pdf_ok else "",
                pdf_error=pdf_error, groups=info)


@app.post("/api/reports")
def api_reports():
    data = request.get_json(force=True) or {}
    picks = {
        "detect": [nz(x) for x in (data.get("detect") or []) if nz(x)],
        "socket": [nz(x) for x in (data.get("socket") or []) if nz(x)],
        "package": [nz(x) for x in (data.get("package") or []) if nz(x)],
        "daily": [nz(x) for x in (data.get("daily") or []) if nz(x)],
    }
    want_pdf = data.get("pdf", True) is not False
    tid = start_task(lambda prog: do_reports(prog, picks, want_pdf))
    return jsonify(ok=True, task=tid)


# ------------------------------ SH/T 3503 标准表 ------------------------------

def do_sht_generate(prog, data):
    """后台生成 J412-1/2、J413-1/2 四张标准表（PDF + Word）。"""
    prog(5, "读取焊口数据…")
    lines = [nz(x) for x in (data.get("lines") or []) if nz(x)]
    with db() as conn:
        welds = [dict(r) for r in conn.execute("SELECT * FROM welds")]
        settings = {k: v for k, v in conn.execute("SELECT key,value FROM settings")}
    # 页面临时填写的表头字段，覆盖设置中的默认值
    field_map = {
        "unit": "pipe",          # 单位工程名称
        "supervisor": "supervisor",  # 监理单位
        "builder": "builder",        # 施工单位
        "level": "level",            # 管道级别
        "area": "area",              # 区号
        "category": "category",      # 检测类别号
    }
    for src_key, cfg_key in field_map.items():
        val = nz(data.get(src_key))
        if val:
            settings[cfg_key] = val
    want_pdf = data.get("pdf", True) is not False
    result = sht3503.generate(
        welds, lines, settings, OUTPUT_DIR,
        progress=lambda f: prog(10 + 85 * f, f"生成标准表 {int(f * 100)}%…"),
        want_pdf=want_pdf)
    if not result.get("ok"):
        raise ValueError(result.get("error", "生成失败"))
    with db() as conn:
        conn.execute(
            "INSERT INTO generations(created_at,codes,count,xlsx,pdf) VALUES(?,?,?,?,?)",
            (dt.datetime.now().isoformat(timespec="seconds"),
             json.dumps([g["line"] for g in result["groups"]], ensure_ascii=False),
             len(result["groups"]) * 8, "", ""),
        )
    return dict(ok=True, groups=result["groups"])


@app.post("/api/sht-generate")
def api_sht_generate():
    """异步生成标准表，返回任务号；前端轮询进度，避免长请求被浏览器/代理断开。"""
    data = request.get_json(force=True) or {}
    lines = [nz(x) for x in (data.get("lines") or []) if nz(x)]
    if not lines:
        return jsonify(ok=False, error="请选择至少一个管线号"), 400
    if data.get("sync"):
        try:
            return jsonify(do_sht_generate(lambda p, m=None: None, data))
        except Exception as e:
            return jsonify(ok=False, error=f"生成失败：{e}"), 500
    tid = start_task(lambda prog: do_sht_generate(prog, data))
    return jsonify(ok=True, task=tid)


@app.get("/api/history")
def api_history():
    line = request.args.get("line", "").strip()
    with db() as conn:
        rows = [dict(r) for r in conn.execute("SELECT * FROM generations ORDER BY id DESC LIMIT 30")]
        if line:
            kept = []
            for h in rows:
                try:
                    codes = json.loads(h.get("codes") or "[]")
                except Exception:
                    codes = [h.get("codes") or ""]
                hit = False
                for code in codes:
                    code = str(code)
                    if line in code:
                        hit = True
                        break
                    # 委托编号 / 生成号 → 反查焊口所属管线
                    if conn.execute(
                        "SELECT 1 FROM welds WHERE (rt1=? OR rt2=? OR unit=?) AND line LIKE ? LIMIT 1",
                        (code, code, code, f"%{line}%"),
                    ).fetchone():
                        hit = True
                        break
                if hit:
                    kept.append(h)
            rows = kept
    return jsonify(ok=True, rows=rows)


@app.get("/api/download/<path:name>")
def api_download(name):
    p = (OUTPUT_DIR / name).resolve()
    if not str(p).startswith(str(OUTPUT_DIR.resolve())) or not p.exists():
        return "文件不存在", 404
    return send_file(p, as_attachment=True, download_name=name)


# ------------------------- 试压包资料生成 -------------------------

def auto_fill_from_welds(pkg_no="SYB-001", keep_manual=True):
    """从焊缝台账的 AF~AT 试压包参数列生成三张参数表。

    所有试压包资料所需字段都直接来自用户自己的 Excel 模板：
    - 试压包级 AF~AN（内部 48~56）：试压包编号/系统编号/系统名称/设计压力/试压介质/
      试验压力/吹扫/清洗/试压包类型
    - 管线级 AO~AT（内部 57~62）：管线设计温度/管线设计压力/管道级别/操作介质/
      泄漏性试验/P&ID图号（单线号由管线号/页码自动生成）
    - 已有列复用：C 管线号+等级（持更）/单线号、I 材质、K 探伤比例、AE 页码、A 图号

    Excel 有值一律以 Excel 为准；keep_manual=True 时 Excel 留空的字段保留软件里
    已有的手工值，避免重复导入丢失人工补充。
    """
    pkg_no = nz(pkg_no) or "SYB-001"
    pkg_data.DB_PATH = DB_PATH
    pkg_data.init_db()
    with db() as conn:
        welds = [dict(r) for r in conn.execute("SELECT * FROM welds")]

    line_map, pkg_map, pages = {}, {}, {}
    for w in welds:
        try:
            d = json.loads(w.get("payload") or "{}")
        except Exception:
            d = {}
        g = lambda c: nz(d.get(f"c{c}"))
        ln = nz(w.get("line") or g(4))
        if not ln:
            continue
        pno = g(48)
        pr = pkg_map.setdefault(pno or pkg_no, {
            "sys_no": "", "sys_name": "", "design_temp": "", "design_press": "",
            "medium": "", "test_press": "", "blow": "", "clean": "", "pkg_type": "",
        })
        for key, col in (("sys_no", 49), ("sys_name", 50), ("design_press", 51),
                         ("medium", 52), ("test_press", 53), ("blow", 54),
                         ("clean", 55), ("pkg_type", 56)):
            v = g(col)
            if v and not pr[key]:
                pr[key] = v
        if g(57) and not pr["design_temp"]:
            pr["design_temp"] = g(57)

        rec = line_map.setdefault(ln, {
            "line_no": ln, "design_temp": "", "design_press": "", "line_level": "",
            "rt_ratio": "", "material": "", "op_medium": "", "leak_test": "",
            "pid_no": "", "pkg_no": pno, "single_no": "",
        })
        for key, col, fb in (("design_temp", 57, None), ("design_press", 58, None),
                             ("line_level", 59, None), ("rt_ratio", 14, None),
                             ("material", 12, None), ("op_medium", 60, None),
                             ("leak_test", 61, None), ("pid_no", 62, 1)):
            v = g(col) or (g(fb) if fb else "")
            if v and not rec[key]:
                rec[key] = v
        c5 = g(5)
        if c5.startswith(ln) and len(c5) > len(ln) and not rec["line_level"]:
            rec["line_level"] = c5[len(ln):].lstrip("-_ ")
        pg, sn = g(44), g(63)
        if pg and not pages.get(ln):
            pages[ln] = pg
        if pno and not rec["pkg_no"]:
            rec["pkg_no"] = pno
        if sn and not rec["single_no"]:
            rec["single_no"] = sn

    pkg_rows = []
    for pno, pr in pkg_map.items():
        row = {"pkg_no": pno, **pr}
        if not row["blow"]:
            row["blow"] = "是"
        if not row["clean"]:
            row["clean"] = "是"
        if not row["pkg_type"]:
            row["pkg_type"] = "水压"
        pkg_rows.append(row)
    if not pkg_rows:
        pkg_rows = [{"pkg_no": pkg_no, "sys_no": "", "sys_name": "", "design_temp": "",
                     "design_press": "", "medium": "", "test_press": "",
                     "blow": "是", "clean": "是", "pkg_type": "水压"}]

    line_rows = [{k: r[k] for k in pkg_data.LINE_COLS} for r in line_map.values()]
    pl_rows = [{"line_no": ln, "pkg_no": r["pkg_no"] or pkg_no,
                "page": pages.get(ln, ""), "single_no": r["single_no"]}
               for ln, r in line_map.items()]

    if keep_manual:
        with db() as conn:
            old_pkg = {r["pkg_no"]: dict(r) for r in conn.execute("SELECT * FROM pkg_ref")}
            old_line = {r["line_no"]: dict(r) for r in conn.execute("SELECT * FROM line_ref")}
            old_pl = {r["line_no"]: dict(r) for r in conn.execute("SELECT * FROM pkg_lines")}
        for r in pkg_rows:
            o = old_pkg.get(r["pkg_no"])
            if o:
                for k in pkg_data.PKG_COLS:
                    if not r.get(k) and o.get(k):
                        r[k] = o[k]
        for r in line_rows:
            o = old_line.get(r["line_no"])
            if o:
                for k in pkg_data.LINE_COLS:
                    if not r.get(k) and o.get(k):
                        r[k] = o[k]
        for r in pl_rows:
            o = old_pl.get(r["line_no"])
            if o:
                if not line_map[r["line_no"]]["pkg_no"] and o.get("pkg_no"):
                    r["pkg_no"] = o["pkg_no"]
                r["page"] = r["page"] or o.get("page", "")
                r["single_no"] = r["single_no"] or o.get("single_no", "")

    with db() as conn:
        pkg_data.clear_table("line_ref")
        pkg_data.clear_table("pkg_lines")
        pkg_data.clear_table("pkg_ref")
        pkg_data.upsert("pkg_ref", pkg_rows)
        pkg_data.upsert("line_ref", line_rows)
        pkg_data.upsert("pkg_lines", pl_rows)
        pkg_n = conn.execute("SELECT COUNT(*) FROM pkg_ref").fetchone()[0]
        line_n = conn.execute("SELECT COUNT(*) FROM line_ref").fetchone()[0]
        pl_n = conn.execute("SELECT COUNT(*) FROM pkg_lines").fetchone()[0]
    return {"pkg_no": pkg_no, "pkg": pkg_n, "lines": line_n, "pkg_lines": pl_n}


@app.post("/api/pkg/auto-fill")
def api_pkg_auto_fill():
    """从本软件焊缝台账自动生成试压包参数表。"""
    data = request.get_json(force=True) or {}
    try:
        return jsonify(ok=True, **auto_fill_from_welds(
            pkg_no=data.get("pkg_no", "SYB-001"),
            keep_manual=data.get("keep_manual", True)))
    except Exception as e:
        return jsonify(ok=False, error=f"{type(e).__name__}: {e}"), 500


PKG_TABLES = ("pkg_ref", "line_ref", "pkg_lines")


@app.get("/api/pkg/tables")
def api_pkg_tables():
    """读取三张参数表 + 生成功能清单。"""
    return jsonify(ok=True,
                   tables={t: pkg_data.list_table(t) for t in PKG_TABLES},
                   kinds=[{"key": k, "label": pressure_package.KIND_LABELS.get(k, k)}
                          for k in pressure_package.ALL_KINDS])


@app.post("/api/pkg/tables/<table>")
def api_pkg_table_save(table):
    """保存参数表：整表替换（前端表格编辑后一次性提交）。"""
    if table not in PKG_TABLES:
        return jsonify(ok=False, error="未知表"), 400
    data = request.get_json(force=True) or {}
    rows = data.get("rows")
    if not isinstance(rows, list):
        return jsonify(ok=False, error="rows 必须是数组"), 400
    try:
        pkg_data.upsert(table, rows)
        return jsonify(ok=True, rows=pkg_data.list_table(table))
    except Exception as e:
        return jsonify(ok=False, error=str(e)), 500


@app.post("/api/pkg/import-reference")
def api_pkg_import_reference():
    """从宏的「参考数据」xlsx 导入试压包/管线/弹簧参数。"""
    import openpyxl as _oxl
    path = (request.get_json(force=True) or {}).get("path", "")
    if not path or not os.path.isfile(path):
        return jsonify(ok=False, error="文件不存在"), 400
    try:
        wb = _oxl.load_workbook(path, data_only=True, read_only=True)
        ws = wb["参考数据"] if "参考数据" in wb.sheetnames else wb.active
        def cv(r, c):
            v = ws.cell(r, c).value
            return str(v).strip() if v is not None else ""
        pkg_rows, line_rows, spring_rows = [], [], []
        r = 3
        while cv(r, 1):
            pkg_rows.append({"pkg_no": cv(r,1), "sys_no": cv(r,2), "sys_name": cv(r,3),
                             "design_temp": cv(r,4), "design_press": cv(r,5), "medium": cv(r,6),
                             "test_press": cv(r,7), "blow": cv(r,8), "clean": cv(r,9),
                             "pkg_type": cv(r,10)})
            r += 1
        r = 3
        while cv(r, 13):
            line_rows.append({"line_no": cv(r,13), "design_temp": cv(r,14), "design_press": cv(r,15),
                              "line_level": cv(r,16), "rt_ratio": cv(r,17), "material": cv(r,18),
                              "op_medium": cv(r,19), "leak_test": cv(r,20), "pid_no": cv(r,21)})
            r += 1
        r = 3
        while cv(r, 24):
            spring_rows.append({"pkg_no": cv(r,24), "line_no": cv(r,25), "spring_no": cv(r,26),
                                "structure": cv(r,27), "load_design": cv(r,28),
                                "load_install": cv(r,29), "v_disp": cv(r,30), "h_disp": cv(r,31)})
            r += 1
        wb.close()
        pkg_data.upsert("pkg_ref", pkg_rows)
        pkg_data.upsert("line_ref", line_rows)
        # 弹簧数据存到 springs 表
        import sqlite3 as _sq
        with _sq.connect(DB_PATH) as conn:
            conn.execute("""CREATE TABLE IF NOT EXISTS springs (
                id INTEGER PRIMARY KEY AUTOINCREMENT, pkg_no TEXT, line_no TEXT,
                spring_no TEXT, structure TEXT, load_design TEXT,
                load_install TEXT, v_disp TEXT, h_disp TEXT)""")
            conn.execute("DELETE FROM springs")
            for x in spring_rows:
                conn.execute("INSERT INTO springs(pkg_no,line_no,spring_no,structure,load_design,load_install,v_disp,h_disp) VALUES(?,?,?,?,?,?,?,?)",
                             tuple(x.get(k, "") for k in ("pkg_no","line_no","spring_no","structure","load_design","load_install","v_disp","h_disp")))
        return jsonify(ok=True, pkg=len(pkg_rows), lines=len(line_rows), springs=len(spring_rows))
    except Exception as e:
        return jsonify(ok=False, error=f"{type(e).__name__}: {e}"), 500


@app.post("/api/pkg/browse")
def api_pkg_browse():
    """浏览本机目录（供「选择保存文件夹」用）。只返回子目录，不碰文件。"""
    data = request.get_json(force=True) or {}
    raw = (data.get("path") or "").strip()
    if not raw:
        # 根部：返回系统盘符 + 用户目录 + 默认 output
        roots = []
        for d in Path("/").iterdir() if os.name != "nt" else [Path(f"{c}:\\") for c in "ABCDEFGHIJKLMNOPQRSTUVWXYZ"]:
            try:
                if d.exists():
                    roots.append(str(d))
            except OSError:
                pass
        return jsonify(ok=True, path="", parent=None,
                       dirs=roots[:8], current=str(OUTPUT_DIR))
    p = Path(raw).expanduser()
    try:
        if not p.exists() or not p.is_dir():
            return jsonify(ok=False, error="目录不存在"), 400
        dirs, files = [], []
        for c in sorted(p.iterdir(), key=lambda x: x.name.lower()):
            try:
                if c.is_dir():
                    dirs.append(str(c))
                elif data.get("files") and c.is_file() and c.suffix.lower() in (".xlsx", ".xlsm", ".xls") and not c.name.startswith("~$"):
                    files.append(str(c))
            except OSError:
                pass
        parent = str(p.parent) if p.parent != p else None
        return jsonify(ok=True, path=str(p), parent=parent, dirs=dirs, files=files)
    except PermissionError:
        return jsonify(ok=False, error="无权限访问该目录"), 403
    except Exception as e:
        return jsonify(ok=False, error=str(e)), 400


@app.post("/api/pkg/generate")
def api_pkg_generate():
    """生成试压包资料（异步任务）。可指定保存文件夹 out_dir。"""
    data = request.get_json(force=True) or {}
    pkg_nos = [x for x in (data.get("pkgs") or []) if str(x).strip()]
    if not pkg_nos:
        return jsonify(ok=False, error="请选择试压包"), 400
    kinds = data.get("kinds") or None
    want_pdf = data.get("pdf", True) is not False
    # 保存文件夹：默认 output；可自定义（会校验可写）
    out_dir = OUTPUT_DIR
    custom = (data.get("out_dir") or "").strip()
    if custom:
        out_dir = Path(custom).expanduser()
        try:
            out_dir.mkdir(parents=True, exist_ok=True)
            test = out_dir / ".write_test"
            test.write_text("ok", encoding="utf-8")
            test.unlink()
        except Exception as e:
            return jsonify(ok=False, error=f"保存文件夹不可写：{e}"), 400
    export_pdf = None
    if want_pdf:
        export_pdf = lambda src, dst: features.export_pdf_fast(Path(src), Path(dst))
    def task(prog):
        with db() as conn:
            settings = {k: v for k, v in conn.execute("SELECT key,value FROM settings")}
        return pressure_package.generate_package(
            pkg_nos, kinds, settings, out_dir, want_pdf=want_pdf,
            export_pdf=export_pdf, prog=prog)
    if data.get("sync"):
        try:
            return jsonify(task(lambda p, m=None: None))
        except Exception as e:
            return jsonify(ok=False, error=f"{type(e).__name__}: {e}"), 500
    tid = start_task(task)
    return jsonify(ok=True, task=tid)


@app.get("/api/pkg/packages")
def api_pkg_packages():
    """列出已生成的试压包文件夹及文件。"""
    result = []
    for d in sorted(OUTPUT_DIR.glob("试压包-*")):
        if d.is_dir():
            files = [f.name for f in sorted(d.iterdir()) if f.is_file()]
            result.append({"name": d.name, "files": files})
    for d in (OUTPUT_DIR / "检测委托单", OUTPUT_DIR / "热处理委托单"):
        pass
    return jsonify(ok=True, packages=result)


def sanitize_preheat_column():
    """清理旧库残留：用户精简库 AC(29) 实为检测方法，不能当实际预热温度。"""
    detect = {"RT", "UT", "MT", "PT", "TOFD", "目视", "射线", "超声", "磁粉", "渗透", "外观"}
    with db() as conn:
        rows = conn.execute("SELECT src_row, payload FROM welds").fetchall()
        changed = []
        for r in rows:
            try:
                d = json.loads(r["payload"] or "{}")
            except Exception:
                continue
            v = str(d.get("c29") or "").strip()
            if v.upper() in detect or v.startswith("#"):
                d["c29"] = ""
                changed.append((json.dumps(d, ensure_ascii=False), r["src_row"]))
        if changed:
            conn.executemany("UPDATE welds SET payload=? WHERE src_row=?", changed)
            print(f"[RT-TOOL] 已清理 {len(changed)} 条预热温度串列数据", flush=True)


init_db()
sanitize_preheat_column()
pressure_package.configure(base=APP_DIR, output_dir=OUTPUT_DIR, db_path=DB_PATH)

if __name__ == "__main__":
    # 本地默认 127.0.0.1；服务器部署设置 RT_TOOL_HOST=0.0.0.0 即可对外开放。
    if not SERVER_MODE and HOST in {"127.0.0.1", "localhost"} and "--no-browser" not in sys.argv:
        threading.Timer(1.0, lambda: webbrowser.open(f"http://127.0.0.1:{PORT}")).start()
    app.run(host=HOST, port=PORT, debug=False, use_reloader=False)
