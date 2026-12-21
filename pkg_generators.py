# -*- coding: utf-8 -*-
"""试压包资料表生成函数（第一批：固定模板类 + 数据行类）。

每个生成函数签名: (pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog) -> dict
被 pressure_package.py 通过 configure() 注入依赖后调用。
"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

import pkg_data
import pressure_package as pp


def setv(ws, addr, value):
    """写单元格；若目标是合并区域的一部分，写到该区域左上角。"""
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
    col, row = coordinate_from_string(addr)
    c = column_index_from_string(col)
    cell = ws.cell(row, c)
    if isinstance(cell, openpyxl.cell.cell.MergedCell):
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= row <= rng.max_row and rng.min_col <= c <= rng.max_col:
                ws.cell(rng.min_row, rng.min_col).value = value
                return
        return
    cell.value = value


def s(v):
    return str(v).strip() if v is not None else ""


def num(v, default=0.0):
    t = str(v).replace("%", "").strip() if v is not None else ""
    if not t:
        return default
    try:
        return float(t)
    except (ValueError, TypeError):
        return default


def is_stainless(mat):
    m = s(mat).upper()
    return ("TP3" in m or bool(re.match(r"S3\d{4}", m)) or
            ("CR" in m and "NI" in m) or "不锈" in m or m.startswith("SS"))


def copy_block(ws, r1, r2, offset):
    for r in range(r1, r2 + 1):
        for c in range(1, ws.max_column + 1):
            src = ws.cell(r, c)
            dst = ws.cell(r + offset, c)
            if not isinstance(dst, openpyxl.cell.cell.MergedCell):
                dst.value = src.value
                if src.has_style:
                    dst._style = src._style


def pkg_lines(pkg, welds):
    """试压包下的管线/单线号列表（去重，保序）。"""
    lines = []
    for w in welds:
        sn = w.get("single_no") or w.get("line")
        if sn and sn not in lines:
            lines.append(sn)
    if not lines:
        lines = [pkg_data.single_no(r) for r in pkg_data.lines_of_pkg(pkg["pkg_no"])]
    return lines


def gen_j103(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """交工技术文件目录：纯模板，填工程名/单位工程名。"""
    wb, ws = pp.tpl("j103")
    setv(ws, "G1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "G2", "单位工程名称：" + s(cfg.get("unit")))
    return pp.save_out(wb, "j103", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)


def gen_j414(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """管道试压包一览表：按试压包列出管线，每页22条，双栏。"""
    lines = pkg_lines(pkg, welds)
    if not lines:
        return {"key": "j414", "skipped": "无管线"}
    wb, ws = pp.tpl("j414")
    setv(ws, "G1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "G2", "单位工程名称：" + s(cfg.get("unit")))
    pages = max(1, (len(lines) + 21) // 22)
    for p in range(1, pages):
        copy_block(ws, 1, 28, 28 * p)
    for i, ln in enumerate(lines):
        page = i // 22
        pos = i % 22
        row = 4 + pos + 28 * page
        if page % 2 == 0:
            setv(ws, f"A{row}", i + 1)
            setv(ws, f"B{row}", ln)
            setv(ws, f"C{row}", pkg["pkg_no"])
        else:
            r2 = 4 + pos
            setv(ws, f"E{r2}", i + 1)
            setv(ws, f"F{r2}", ln)
            setv(ws, f"H{r2}", pkg["pkg_no"])
    return pp.save_out(wb, "j414", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)


def gen_j4061(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """压力试验条件确认：固定模板，按条件填检查结果。"""
    wb, ws = pp.tpl("j4061")
    setv(ws, "F1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "F2", "单位工程名称：" + s(cfg.get("unit")))
    setv(ws, "B3", s(pkg.get("sys_name")))
    setv(ws, "F3", s(pkg.get("sys_no")))
    weld_cnt = len(welds)
    ndt_cnt = sum(1 for w in welds if w.get("rt1"))
    setv(ws, "G7", "符合要求" if weld_cnt else "\\")
    setv(ws, "G14", "符合要求" if weld_cnt else "\\")
    setv(ws, "G8", "符合要求" if ndt_cnt else "\\")
    visual = s(pkg.get("pkg_type")) == "目测"
    for addr in ("G12", "G13", "G15"):
        setv(ws, addr, "\\" if visual else "符合要求")
    setv(ws, "G10", "\\" if "根部阀" in s(pkg.get("sys_name")) else "符合要求")
    setv(ws, "G16", "符合要求" if any(is_stainless(w.get("mat")) for w in welds) else "\\")
    return pp.save_out(wb, "j4061", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)


def gen_j4062(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """压力试验记录：按管线填设计/试验参数。"""
    lines = pkg_lines(pkg, welds)
    wb, ws = pp.tpl("j4062")
    setv(ws, "H1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "H2", "单位工程名称：" + s(cfg.get("unit")))
    setv(ws, "B3", s(pkg.get("sys_name")))
    setv(ws, "I3", s(pkg.get("sys_no")))
    visual = s(pkg.get("pkg_type")) == "目测"
    ambient = f"{s(cfg.get('ambient_temp'))}℃" if s(cfg.get("ambient_temp")) else "/"
    for i, sn in enumerate(lines):
        page = i // 19
        row = 6 + (i % 19) + 13 * page
        base = re.sub(r"-\d\d$", "", sn)
        lr = pkg_data.get_line(base)
        if page > 0 and (i % 19) == 0:
            copy_block(ws, 1, 31, 31 * page)
        setv(ws, f"A{row}", sn)
        setv(ws, f"C{row}", "/" if visual else s(pkg.get("design_press")))
        setv(ws, f"D{row}", s(lr.get("design_temp")) or "/")
        setv(ws, f"E{row}", "/" if visual else ambient)
        setv(ws, f"F{row}", "/" if visual else s(pkg.get("medium")))
        setv(ws, f"H{row}", "/" if visual else ambient)
        setv(ws, f"J{row}", "/" if visual else s(pkg.get("test_press")))
        setv(ws, f"K{row}", "/" if visual else "10/30")
    return pp.save_out(wb, "j4062", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)


def weld_method(w, cfg):
    wt = num(w.get("wt"))
    limit = num(cfg.get("weld_limit"), 6)
    return "GTAW" if wt < limit else "GTAW+SMAW"


def gen_j415(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """焊接工作记录：逐焊口填表，首页12条、续表15条。"""
    wb1, ws1 = pp.tpl("j4151")
    wb2, ws2 = pp.tpl("j4152")
    for ws in (ws1, ws2):
        setv(ws, "H1", "工程名称：" + s(cfg.get("project")))
        setv(ws, "H2", "单位工程名称：" + s(cfg.get("unit")))
    total = len(welds)
    pages = max(1, 1 + (max(0, total - 12) + 14) // 15)
    setv(ws1, "D2", f"共  {pages}  页   第  1  页")
    for p in range(1, pages):
        setv(ws2, f"D{2 + 18 * p}", f"共  {pages}  页   第  {p + 1}  页")
        if p > 0:
            copy_block(ws2, 1, 18, 18 * p)
    for i, w in enumerate(welds):
        if i < 12:
            ws, row = ws1, 4 + i
        else:
            k = i - 12
            ws, row = ws2, 4 + (k % 15) + 18 * (k // 15)
        position = s(w.get("position"))
        fixed = "固定" if ("G" in s(w.get("weld_no")).upper() or "固定" in position) else "活动"
        if cfg.get("use_position"):
            fixed = position or fixed
        od, wt = w.get("od"), w.get("wt")
        spec = f"Φ{od}*{wt}" if od else w.get("spec")
        vals = [w.get("single_no") or w.get("line"), w.get("weld_no"), w.get("welder"),
                spec, w.get("mat"), fixed, weld_method(w, cfg),
                w.get("weld_mat"), w.get("preheat"), w.get("weld_date")]
        for ci, v in enumerate(vals, 1):
            setv(ws, f"{get_column_letter(ci)}{row}", v)
    r1 = pp.save_out(wb1, "j4151", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    r2 = pp.save_out(wb2, "j4152", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    return {"key": "j415", "files": [r1, r2]}


def gen_g402(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """焊接接头报检检查记录：J415 字段 + 检测方法/比例。"""
    wb, ws = pp.tpl("g402")
    setv(ws, "G1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "G2", "单位工程名称：" + s(cfg.get("unit")))
    for i, w in enumerate(welds):
        row = 5 + i
        if row > 22:
            break
        fixed = "固定" if ("G" in s(w.get("weld_no")).upper() or "固定" in s(w.get("position"))) else "活动"
        vals = [i + 1, w.get("single_no") or w.get("line"), w.get("weld_no"), w.get("welder"),
                w.get("spec"), w.get("mat"), fixed, weld_method(w, cfg), w.get("weld_mat"),
                w.get("preheat")]
        for ci, v in enumerate(vals, 1):
            setv(ws, f"{get_column_letter(ci)}{row}", v)
    return pp.save_out(wb, "g402", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)


def gen_j407(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """泄漏性及真空试验记录：仅对 need_leak=是 的管线填表。"""
    need = []
    for sn in pkg_lines(pkg, welds):
        base = re.sub(r"-\d\d$", "", sn)
        lr = pkg_data.get_line(base)
        if s(lr.get("leak_test")) == "是":
            need.append((sn, lr))
    if not need:
        return {"key": "j407", "skipped": "无需泄漏性试验的管线"}
    wb, ws = pp.tpl("j407")
    setv(ws, "H1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "H2", "单位工程名称：" + s(cfg.get("unit")))
    setv(ws, "B3", s(pkg.get("sys_name")))
    setv(ws, "H3", s(pkg.get("sys_no")))
    ambient = f"{s(cfg.get('ambient_temp'))}℃" if s(cfg.get("ambient_temp")) else "/"
    for i, (sn, lr) in enumerate(need):
        page = i // 15
        row = 13 + (i % 15) + 20 * page
        if page > 0 and (i % 15) == 0:
            copy_block(ws, 1, 34, 34 * page)
        setv(ws, f"A{row}", sn)
        setv(ws, f"D{row}", s(lr.get("design_press")))
        setv(ws, f"E{row}", s(lr.get("design_temp")))
        setv(ws, f"F{row}", ambient)
        setv(ws, f"G{row}", ambient)
        setv(ws, f"H{row}", s(lr.get("design_press")))
        setv(ws, f"I{row}", s(cfg.get("leak_medium", "")))
        setv(ws, f"J{row}", "/")
        setv(ws, f"K{row}", "/")
    return pp.save_out(wb, "j407", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)


def gen_j408(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """吹扫清洗检验记录：按 pkg_ref 的吹扫/清洗标志填。"""
    lines = pkg_lines(pkg, welds)
    wb, ws = pp.tpl("j408")
    setv(ws, "G1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "G2", "单位工程名称：" + s(cfg.get("unit")))
    setv(ws, "A3", s(pkg.get("sys_name")))
    setv(ws, "E3", s(pkg.get("sys_no")))
    blow = s(pkg.get("blow"))
    clean = s(pkg.get("clean"))
    setv(ws, "G10", "符合要求" if blow == "是" else "/")
    setv(ws, "G11", "符合要求" if clean == "是" else "/")
    # 逐管线填材质/介质/结果
    for i, sn in enumerate(lines):
        row = 12 + i
        if row > 30:
            break
        base = re.sub(r"-\d\d$", "", sn)
        lr = pkg_data.get_line(base)
        setv(ws, f"A{row}", sn)
        setv(ws, f"B{row}", s(lr.get("material")))
        setv(ws, f"C{row}", s(lr.get("op_medium")))
        setv(ws, f"D{row}", s(cfg.get("blow_medium", "")))
        setv(ws, f"E{row}", s(cfg.get("clean_medium", "")))
        setv(ws, f"F{row}", "合格")
    return pp.save_out(wb, "j408", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
