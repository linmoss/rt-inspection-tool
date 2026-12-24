# -*- coding: utf-8 -*-
"""试压包资料生成 — 数据层与字段映射。

从《焊接数据库及试压包.xlsm》的 VBA 逻辑移植而来：
- 宏的「参考数据」表拆成两张可维护表：pkg_ref（试压包参数）、line_ref（管线设计参数）
- 宏的「试压包编号/页码/单线号」分组字段，通过 pkg_lines 对照表按管线号关联补全
- 宏的「焊接数据库」45 列 → 用户焊缝库 47 列 payload 的映射集中在 FIELD_MAP

本模块只负责数据与映射，不含 Flask 路由与生成逻辑（见 pressure_package.py）。
"""
from __future__ import annotations

import json
import sqlite3
from pathlib import Path

# 外部注入：由 app.py 在导入时设置 DB_PATH
DB_PATH = None

# ---------------- 试压包参数表（对应宏「参考数据」左表 A:J）----------------
PKG_COLS = [
    "pkg_no",       # 试压包编号
    "sys_no",       # 系统编号
    "sys_name",     # 系统名称
    "design_temp",  # 设计温度
    "design_press", # 设计压力
    "medium",       # 试压介质
    "test_press",   # 试验压力
    "blow",         # 吹扫(是/否)
    "clean",        # 清洗(是/否)
    "pkg_type",     # 试压包类型(水压/气压/目测)
]

# ---------------- 管线设计参数表（对应宏「参考数据」右表 M:U）----------------
LINE_COLS = [
    "line_no",      # 管线号
    "design_temp",  # 设计温度
    "design_press", # 设计压力
    "line_level",   # 管道级别
    "rt_ratio",     # 射线检测比例(%)
    "material",     # 材质
    "op_medium",    # 操作介质
    "leak_test",    # 泄漏性试验(是/否)
    "pid_no",       # P&ID图号
]

# ---------------- 试压包-管线对照表（宏的分组关键字段）----------------
PKGLINE_COLS = [
    "line_no",      # 管线号（关联 welds.line / line_ref.line_no）
    "pkg_no",       # 试压包编号
    "page",         # 页码（如 "1/3"，用于生成单线号 管线号-01）
    "single_no",    # 单线号（可选，留空则用 管线号-页码 自动生成）
]

TABLES = {
    "pkg_ref": (PKG_COLS, "pkg_no"),
    "line_ref": (LINE_COLS, "line_no"),
    "pkg_lines": (PKGLINE_COLS, None),
}


def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """建表；可重复调用。独立于 app.py 的 welds 表。"""
    with db() as conn:
        conn.execute("""CREATE TABLE IF NOT EXISTS pkg_ref (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            pkg_no TEXT UNIQUE, sys_no TEXT, sys_name TEXT,
            design_temp TEXT, design_press TEXT, medium TEXT,
            test_press TEXT, blow TEXT, clean TEXT, pkg_type TEXT)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS line_ref (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            line_no TEXT UNIQUE, design_temp TEXT, design_press TEXT,
            line_level TEXT, rt_ratio TEXT, material TEXT,
            op_medium TEXT, leak_test TEXT, pid_no TEXT)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS pkg_lines (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            line_no TEXT, pkg_no TEXT, page TEXT, single_no TEXT)""")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_pkglines_pkg ON pkg_lines(pkg_no)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_pkglines_line ON pkg_lines(line_no)")


def list_table(table):
    cols, _ = TABLES[table]
    with db() as conn:
        rows = [dict(r) for r in conn.execute(f"SELECT * FROM {table} ORDER BY id")]
    return rows


def upsert(table, rows):
    """按主键 upsert；pkg_lines 无主键则整表替换。"""
    cols, pk = TABLES[table]
    with db() as conn:
        if table == "pkg_lines":
            conn.execute("DELETE FROM pkg_lines")
            for r in rows:
                vals = [str(r.get(c, "") or "") for c in cols]
                conn.execute("INSERT INTO pkg_lines(line_no,pkg_no,page,single_no) VALUES(?,?,?,?)", vals)
        else:
            for r in rows:
                key = str(r.get(pk, "") or "").strip()
                if not key:
                    continue
                existing = conn.execute(f"SELECT id FROM {table} WHERE {pk}=?", (key,)).fetchone()
                vals = [str(r.get(c, "") or "") for c in cols]
                if existing:
                    sets = ",".join(f"{c}=?" for c in cols[1:])
                    conn.execute(f"UPDATE {table} SET {sets} WHERE id=?", vals[1:] + [existing["id"]])
                else:
                    ph = ",".join("?" for _ in cols)
                    conn.execute(f"INSERT INTO {table}({','.join(cols)}) VALUES({ph})", vals)


def clear_table(table):
    with db() as conn:
        conn.execute(f"DELETE FROM {table}")


def get_pkg(pkg_no):
    with db() as conn:
        r = conn.execute("SELECT * FROM pkg_ref WHERE pkg_no=?", (pkg_no,)).fetchone()
    return dict(r) if r else {}


def get_line(line_no):
    with db() as conn:
        r = conn.execute("SELECT * FROM line_ref WHERE line_no=?", (line_no,)).fetchone()
    return dict(r) if r else {}


def lines_of_pkg(pkg_no):
    """返回该试压包下的管线对照行列表。"""
    with db() as conn:
        rows = [dict(r) for r in conn.execute(
            "SELECT * FROM pkg_lines WHERE pkg_no=? ORDER BY id", (pkg_no,))]
    return rows


def single_no(row):
    """生成单线号：优先用显式 single_no，否则 管线号-页码取"/"前数字两位。"""
    if row.get("single_no"):
        return row["single_no"]
    line = row.get("line_no", "")
    page = row.get("page", "")
    if "/" in page:
        page = page.split("/", 1)[0]
    if page:
        try:
            page = f"{int(page):02d}"
        except ValueError:
            pass
        return f"{line}-{page}"
    return line


# ---------------- 宏 45 列 ↔ 用户焊缝库字段映射 ----------------
# 宏 SyV(y, n) 含义（试压字段.bas 17列 + 焊接字段.bas 45列）：
#   1试压包编号 2管道编号 3页码 4焊口号 5外径 6壁厚 7焊缝类型 8材质 9焊工号
#   10焊接日期 11焊接位置 12RT委托编号 ... 16检测比例 17实际预热温度
# 用户焊缝库字段：从 payload 的 c1..c47 取（CANON_HEADER 见 app.py）
# 这里定义逻辑字段 -> 用户 payload 列号（1-based）
USER_FIELD_COL = {
    "weld_no": 7,       # 焊口号
    "spec": 10,         # 外径X壁厚
    "mat": 12,          # 材质
    "weld_type": 13,    # 焊接类型（焊缝类型）
    "ratio": 14,        # 探伤比例
    "heat": 15,         # 是否需要热处理
    "welder": 16,       # 焊工号（日报焊工）
    "welder2": 17,      # 焊工辅助列
    "weld_date": 18,    # 焊接日期
    "position": 19,     # 焊接位置
    "method": 20,       # 焊接方法
    "weld_mat": 21,     # 焊材牌号
    "rt1": 25,          # 一次RT委托单编号
    "rt_result1": 26,   # 一次委托检测结果
    "detect_method": 40,  # 检测方法
    "rt2": 31,          # 二次RT委托单编号
    "note": 38,         # 备注
    "detect_time": 39,  # 检测时机
    "groove": 41,       # 坡口形式
    "level": 42,        # 合格等级
    "preheat": None,    # 实际预热温度：用户模板无此列，留空
}


def weld_cells(w):
    """从 welds.payload 还原列字典 {列号: 值}。"""
    try:
        d = json.loads(w.get("payload") or "{}")
    except Exception:
        d = {}
    return {int(k[1:]): v for k, v in d.items() if k.startswith("c")}


def wfield(w, name):
    """取用户焊缝库某逻辑字段值。"""
    col = USER_FIELD_COL.get(name)
    if col is None:
        return ""
    return str(weld_cells(w).get(col, "") or "").strip()


def parse_spec(spec):
    """从 '外径X壁厚' 解析 (外径, 壁厚)。兼容 Φ45*5、φ45X5、45x5 等。"""
    import re
    s = str(spec or "").replace("Φ", "").replace("φ", "").strip()
    m = re.split(r"[xX*×]", s, 1)
    if len(m) == 2:
        return m[0].strip(), m[1].strip()
    return s, ""


def enrich_weld(w, pkg_index=None):
    """把用户焊缝行补全成宏所需的逻辑字段字典。

    pkg_index: {管线号: 对照行}，用于补试压包编号/页码/单线号。
    """
    cells = weld_cells(w)
    line = str(w.get("line") or cells.get(4, "") or "").strip()
    pl = (pkg_index or {}).get(line, {})
    od, wt = parse_spec(str(w.get("spec") or cells.get(10, "")))
    d = {
        "line": line,
        "unit": str(w.get("unit") or cells.get(5, "") or "").strip(),
        "pkg_no": pl.get("pkg_no", ""),
        "page": pl.get("page", ""),
        "single_no": single_no(pl) if pl else line,
        "weld_no": wfield(w, "weld_no"),
        "od": od, "wt": wt,
        "spec": str(w.get("spec") or cells.get(10, "") or "").strip(),
        "weld_type": wfield(w, "weld_type"),
        "mat": str(w.get("mat") or cells.get(12, "") or "").strip(),
        "position": wfield(w, "position"),
        "welder": str(w.get("welder") or cells.get(16, "") or "").strip(),
        "welder2": wfield(w, "welder2"),
        "weld_date": wfield(w, "weld_date"),
        "method": str(w.get("method") or cells.get(20, "") or "").strip(),
        "weld_mat": wfield(w, "weld_mat"),
        "rt1": str(w.get("rt1") or cells.get(25, "") or "").strip(),
        "ratio": str(w.get("ratio") or cells.get(14, "") or "").strip(),
        "rt2": str(w.get("rt2") or cells.get(31, "") or "").strip(),
        "heat": str(w.get("heat") or wfield(w, "heat")).strip(),
        "groove": str(w.get("groove") or wfield(w, "groove")).strip(),
        "note": str(w.get("note") or wfield(w, "note")).strip(),
        "detect_time": str(w.get("detect_time") or wfield(w, "detect_time")).strip(),
        "detect_method": wfield(w, "detect_method"),
        "rt_result1": wfield(w, "rt_result1"),
        "level": wfield(w, "level"),
        "preheat": wfield(w, "preheat"),
    }
    return d
