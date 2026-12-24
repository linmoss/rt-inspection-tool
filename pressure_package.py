# -*- coding: utf-8 -*-
"""试压包资料生成 — 从《焊接数据库及试压包.xlsm》VBA 移植。

16 张资料表 + 焊接口系委托单/统计，按试压包编号批量生成。
数据源：用户焊缝库 welds + pkg_ref/line_ref/pkg_lines 三张参数表。
模板：assets/sytemplates/ 下 16 张 xlsx（从宏工作簿抽取，保留格式）。

字段映射与生成逻辑来自宏源码逐行分析，见 _macro_dump.txt。
"""
from __future__ import annotations

import datetime as dt
import json
import re
import shutil
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

import pkg_data

BASE = None      # 资源目录（APP_DIR）
OUTPUT_DIR = None
DB_PATH = None

TPL_DIR = None   # BASE/assets/sytemplates

# 模板映射（表key -> 文件名）
TPL = {
    "j103": "J103_交工技术文件目录.xlsx",
    "j414": "J414_管道试压包一览表.xlsx",
    "j403": "J403_弹簧支吊架.xlsx",
    "j4061": "J406-1_压力试验条件确认.xlsx",
    "j4062": "J406-2_压力试验记录.xlsx",
    "j4121": "J412-1_无损检测结果汇总.xlsx",
    "j4122": "J412-2_无损检测结果汇总续.xlsx",
    "j4131": "J413-1_无损检测数量统计.xlsx",
    "j4132": "J413-2_无损检测数量统计续.xlsx",
    "j4151": "J415-1_焊接工作记录.xlsx",
    "j4152": "J415-2_焊接工作记录续.xlsx",
    "g402": "G402_报检检查记录.xlsx",
    "j407": "J407_泄漏性真空试验.xlsx",
    "j408": "J408_吹扫清洗检验记录.xlsx",
    "g414": "G414_检测委托单.xlsx",
    "pwht": "PWHT_热处理委托单.xlsx",
}

# 每张表的输出文件名前缀（宏里的 a./b./c... 编号）
FILE_PREFIX = {
    "j103": "a.交工技术文件目录", "j414": "b.管道试压包一览表",
    "j403": "c.弹簧支吊架安装检验记录", "j4061": "d.管道系统压力试验条件确认记录",
    "j4062": "e.管道系统压力试验记录", "j4121": "f.管道无损检测结果汇总表",
    "j4122": "g.管道无损检测结果汇总表(续)", "j4131": "h.管道无损检测数量统计表",
    "j4132": "i.管道无损检测数量统计表(续)", "j4151": "j.管道焊接工作记录",
    "j4152": "k.管道焊接工作记录(续)", "g402": "l.管道焊接接头报检检查记录",
    "j407": "m.泄漏性及真空试验记录", "j408": "n.管道吹扫清洗检验记录",
    "j408_blow": "n.管道吹扫检验记录", "j408_clean": "o.管道清洗检验记录",
    "g414": "检测委托单", "pwht": "热处理委托单",
}


def configure(base, output_dir, db_path):
    global BASE, OUTPUT_DIR, DB_PATH, TPL_DIR
    BASE = Path(base)
    OUTPUT_DIR = Path(output_dir)
    DB_PATH = str(db_path)
    TPL_DIR = BASE / "assets" / "sytemplates"
    pkg_data.DB_PATH = DB_PATH
    pkg_data.init_db()


def log(prog, pct, msg):
    if prog:
        prog(pct, msg)


# 每张表一页（一个数据块）的行数、有效打印列数。
# 分页必须按块强制断开，否则 Excel 自动分页会把每块最后一行（日期/底边框）挤到下一页。
PRINT_SPECS = {
    "j103": (30, 8), "j414": (28, 8), "j403": (30, 9),
    "j4061": (23, 8), "j4062": (31, 11),
    "j4121": (19, 18), "j4122": (18, 18),
    "j4131": (21, 22), "j4132": (19, 22),
    "j4151": (21, 10), "j4152": (18, 10),
    "g402": (21, 15), "j407": (34, 11), "j408": (33, 8),
    "j408_blow": (33, 8), "j408_clean": (33, 8),
    "g414": (28, 13), "pwht": (29, 12),
}


def tpl(key):
    """加载模板副本，返回 (workbook, worksheet)。"""
    path = TPL_DIR / TPL[key]
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    # 工程名称/单位工程名称：楷体 5 号字（10.5pt）
    for row in ws.iter_rows(min_row=1, max_row=3):
        for c in row:
            if c.value and "工程名称" in str(c.value):
                f = c.font.copy()
                f.name = "楷体"
                f.sz = 10.5
                c.font = f
    return wb, ws


def finalize_print(ws, key):
    """按块设置打印区域、手动分页符和一页宽适配，保证每块表格完整打印。"""
    block_rows, max_col = PRINT_SPECS.get(key, (ws.max_row, ws.max_column))
    blocks = max(1, (ws.max_row + block_rows - 1) // block_rows)
    last_row = block_rows * blocks
    ws.print_area = f"A1:{get_column_letter(max_col)}{last_row}"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.scale = None
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = blocks
    ws.row_breaks.brk = [Break(id=block_rows * p) for p in range(1, blocks)]


def save_out(wb, key, pkg_no, out_dir, want_pdf, export_pdf=None, prog=None):
    """保存到 试压包-<编号>/ 目录；按需导出 PDF。"""
    folder = Path(out_dir) / f"试压包-{pkg_no}"
    folder.mkdir(parents=True, exist_ok=True)
    name = f"{FILE_PREFIX[key]}_{pkg_no}"
    xlsx = folder / (name + ".xlsx")
    finalize_print(wb.active, key)
    wb.save(xlsx)
    pdf = None
    if want_pdf and export_pdf:
        try:
            pdf = folder / (name + ".pdf")
            export_pdf(xlsx, pdf)
            if not pdf.exists():
                pdf = None
        except Exception:
            pdf = None
    return {"key": key, "xlsx": str(xlsx), "pdf": str(pdf) if pdf else None}


def clear_rows(ws, start_row, end_row, max_col):
    for r in range(start_row, end_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                cell.value = None


def setv(ws, addr, value):
    """写单元格（合并区域写左上角）。"""
    try:
        ws[addr] = value
    except AttributeError:
        rng = ws[addr]
        ws.cell(rng.min_row, rng.min_col).value = value


def num(v, default=0.0):
    try:
        return float(str(v).replace("%", "").strip())
    except (ValueError, TypeError):
        return default


def s(v):
    return str(v).strip() if v is not None else ""


def load_welds():
    import sqlite3
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    rows = [dict(r) for r in conn.execute("SELECT * FROM welds")]
    conn.close()
    return rows


def build_index():
    """管线号 -> 对照行 索引。"""
    import sqlite3
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    rows = [dict(r) for r in conn.execute("SELECT * FROM pkg_lines")]
    conn.close()
    idx = {}
    for r in rows:
        idx.setdefault(r["line_no"], r)
    return idx


# ============================================================
#  总调度：按试压包生成整套资料
# ============================================================

# 选用的生成表（可前端勾选子集）
# 与宏「试压包」窗体的资料按钮一一对应（G414/PWHT 属焊接委托流程，不混入试压包资料）
ALL_KINDS = ["j103", "j414", "j403", "j4061", "j4062",
             "j412", "j413", "j415", "g402", "j407", "j408"]

KIND_LABELS = {
    "j103": "交工技术文件目录", "j414": "管道试压包一览表",
    "j403": "弹簧支吊架安装检验记录", "j4061": "压力试验条件确认记录",
    "j4062": "管道系统压力试验记录", "j412": "无损检测结果汇总表",
    "j413": "无损检测数量统计表", "j415": "管道焊接工作记录",
    "g402": "焊接接头报检检查记录", "j407": "泄漏性及真空试验记录",
    "j408": "管道吹扫清洗检验记录", "g414": "检测委托单",
    "pwht": "热处理委托单",
}


def build_cfg(app_settings):
    """从 app settings 提取生成所需配置。"""
    cfg = {}
    for k in ("project", "unit", "pipe", "supervisor", "builder", "area",
              "category", "level", "std", "ratio", "ambient_temp", "blow_medium",
              "clean_medium", "leak_medium", "weld_limit"):
        cfg[k] = app_settings.get(k, "")
    cfg["unit"] = cfg.get("unit") or cfg.get("pipe", "")
    return cfg


def load_spring_data():
    """弹簧数据（可选表 springs），返回行列表。"""
    import sqlite3
    try:
        conn = sqlite3.connect(DB_PATH)
        conn.row_factory = sqlite3.Row
        rows = [dict(r) for r in conn.execute("SELECT * FROM springs")]
        conn.close()
        return rows
    except sqlite3.Error:
        return []


def generate_package(pkg_nos, kinds, settings, out_dir, want_pdf=True,
                     export_pdf=None, prog=None, single=False):
    """生成指定试压包的一套资料。

    pkg_nos: 试压包编号列表；kinds: ALL_KINDS 子集；
    返回 {ok, packages:[{pkg, files:[...], skipped:[...]}]}
    """
    import pkg_generators as g1
    import pkg_generators2 as g2

    dispatch = {
        "j103": g1.gen_j103, "j414": g1.gen_j414, "j4061": g1.gen_j4061,
        "j4062": g1.gen_j4062, "j415": g1.gen_j415, "g402": g1.gen_g402,
        "j407": g1.gen_j407, "j408": g1.gen_j408,
        "j403": g2.gen_j403, "j412": g2.gen_j412, "j413": g2.gen_j413,
        "g414": g2.gen_g414, "pwht": g2.gen_pwht,
    }
    cfg = build_cfg(settings)
    cfg["springs"] = load_spring_data()
    kinds = [k for k in (kinds or ALL_KINDS) if k in dispatch]
    if not kinds:
        kinds = list(ALL_KINDS)

    all_welds = load_welds()
    idx = build_index()
    enriched = [pkg_data.enrich_weld(w, idx) for w in all_welds]

    packages = []
    total = len(pkg_nos) * len(kinds)
    done = 0
    for pkg_no in pkg_nos:
        pkg = pkg_data.get_pkg(pkg_no)
        if not pkg:
            pkg = {"pkg_no": pkg_no}
        welds = [w for w in enriched if w.get("pkg_no") == pkg_no]
        files, skipped = [], []
        for kind in kinds:
            done += 1
            if prog:
                prog(done / max(1, total), f"生成 {KIND_LABELS.get(kind, kind)}（{pkg_no}）…")
            try:
                res = dispatch[kind](pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog)
                if res.get("skipped"):
                    skipped.append(f"{KIND_LABELS.get(kind)}：{res['skipped']}")
                elif res.get("files"):
                    files.extend(res["files"] if isinstance(res["files"], list) else [res["files"]])
                else:
                    files.append(res)
            except Exception as e:
                skipped.append(f"{KIND_LABELS.get(kind)}：生成失败 {type(e).__name__} {e}")
        packages.append({"pkg": pkg_no, "welds": len(welds), "files": files, "skipped": skipped})
    return {"ok": True, "packages": packages}
