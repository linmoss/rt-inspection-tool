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
from openpyxl.worksheet.cell_range import CellRange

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
    """整块复制一页（值+样式+行高+合并区），供多页资料表追加新页。

    合并区与行高必须一起复制，否则第 2 页起表头会塌成单列窄格、文字竖排。
    直接登记 CellRange，跳过 merge_cells() 的边框重算以保证数百页速度。
    """
    max_col = ws.max_column  # 只算一次：openpyxl 的 max_column 会遍历全表单元格，放循环内是平方级开销
    merges = [r for r in ws.merged_cells.ranges
              if r.min_row >= r1 and r.max_row <= r2]
    heights = {r: ws.row_dimensions[r].height for r in range(r1, r2 + 1)
               if ws.row_dimensions[r].height is not None}
    for r in range(r1, r2 + 1):
        dr = r + offset
        for c in range(1, max_col + 1):
            src = ws.cell(r, c)
            dst = ws.cell(dr, c)
            if not isinstance(dst, openpyxl.cell.cell.MergedCell):
                dst.value = src.value
                if src.has_style:
                    dst._style = src._style
        if r in heights:
            ws.row_dimensions[dr].height = heights[r]
    for rng in merges:
        ws.merged_cells.ranges.add(
            CellRange(min_col=rng.min_col, min_row=rng.min_row + offset,
                      max_col=rng.max_col, max_row=rng.max_row + offset))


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


def nde_batch(req):
    """检测批号 = 委托编号最后两段，如 5921-GYGD-RT-0007 -> RT-0007（宏 NdeBatch）。"""
    t = s(req)
    parts = t.rsplit("-", 2)
    return "-".join(parts[-2:]) if len(parts) >= 3 else t


def pct_norm(v, keep_zero=True):
    """探伤比例统一成百分比文本；#N/A、/、- 等非法值返回空。"""
    t = s(v).replace("%", "").strip()
    if not t or t.startswith("#") or t in ("/", "\\", "-", "—", "无"):
        return ""
    try:
        d = float(t)
    except ValueError:
        return ""
    if 0 < d <= 1:
        d *= 100
    if d < 0 or (d == 0 and not keep_zero):
        return ""
    return f"{d:.0f}%" if abs(d - round(d)) < 0.0001 else f"{d:.1f}%"


def nde_methods(welds):
    """按宏 RT/PT/UT/MT 委托编号统计无损检测方法。"""
    labels = []
    for key, label in (("rt1", "射线检测"), ("pt", "渗透检测"),
                       ("ut", "超声检测"), ("mt", "磁粉检测")):
        if any(s(w.get(key)) for w in welds):
            labels.append(label)
    return "/".join(labels) if labels else "/"


def package_ratio_text(pkg_no):
    """宏 G402 N3：逐管线取参考数据检测比例，去重逗号拼接并加 %。"""
    vals = []
    for row in pkg_data.lines_of_pkg(pkg_no):
        lr = pkg_data.get_line(row["line_no"])
        txt = pct_norm(lr.get("rt_ratio"), keep_zero=False)
        if txt and txt not in vals:
            vals.append(txt)
    vals.sort(key=lambda t: float(t.rstrip("%")))
    return ",".join(vals) if vals else "/"


def pressure_note(welds):
    """宏 J406-1 A17 备注：按管线级别分组列出本包管线（SyPressureNote）。"""
    groups = {"为非压力管道": [], "为GC1级管道": [], "为GC2级管道": [],
              "为GC3级管道": [], "为GCD级管道": []}
    missing = []
    seen = set()
    for w in welds:
        ln = s(w.get("line"))
        if not ln or ln.upper() in seen:
            continue
        seen.add(ln.upper())
        lr = pkg_data.get_line(ln)
        lv = s(lr.get("line_level")).replace(" ", "").replace("\u3000", "").upper()
        if lv in ("GC1", "GC2", "GC3", "GCD"):
            groups["为" + lv + "级管道"].append(ln)
        elif lv in ("/", "\\", "-", "－", "／", "＼", "—", "无", "非压力", "非压力管道"):
            groups["为非压力管道"].append(ln)
        elif not lv:
            missing.append(ln)
        else:
            k = "管道级别为" + s(lr.get("line_level"))
            groups.setdefault(k, []).append(ln)
    parts = [("、".join(v) + k) for k, v in groups.items() if v]
    if missing:
        parts.append("、".join(missing) + "未查到管道级别")
    return "；".join(parts)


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
    # 与 VBA 宏一致：一页双栏各 22 条（共 44 条），超过才复制下一页 28 行块
    pages = max(1, (len(lines) + 43) // 44)
    for p in range(1, pages):
        copy_block(ws, 1, 28, 28 * p)
    for i, ln in enumerate(lines):
        page, pos = i // 44, i % 44
        row = 4 + (pos if pos < 22 else pos - 22) + 28 * page
        if pos < 22:
            setv(ws, f"A{row}", i + 1)
            setv(ws, f"B{row}", ln)
            setv(ws, f"C{row}", pkg["pkg_no"])
        else:
            setv(ws, f"E{row}", i + 1)
            setv(ws, f"F{row}", ln)
            setv(ws, f"H{row}", pkg["pkg_no"])
    return pp.save_out(wb, "j414", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)


def gen_j4061(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """压力试验条件确认：固定模板，按条件填检查结果。"""
    wb, ws = pp.tpl("j4061")
    setv(ws, "F1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "F2", "单位工程名称：" + s(cfg.get("unit")))
    setv(ws, "B3", s(pkg.get("sys_name")))
    setv(ws, "F3", s(pkg.get("sys_no")))
    # 宏：G7/G14 按有焊口号的焊口数；G8 按 RT/PT/UT/MT 委托编号总数
    weld_cnt = sum(1 for w in welds if s(w.get("weld_no")))
    ndt_cnt = sum(sum(1 for w in welds if s(w.get(k))) for k in ("rt1", "pt", "ut", "mt"))
    setv(ws, "G7", "符合要求" if weld_cnt else "\\")
    setv(ws, "G14", "符合要求" if weld_cnt else "\\")
    setv(ws, "G8", "符合要求" if ndt_cnt else "\\")
    visual = s(pkg.get("pkg_type")) == "目测"
    for addr in ("G12", "G13", "G15"):
        setv(ws, addr, "\\" if visual else "符合要求")
    setv(ws, "G10", "\\" if "根部阀" in s(pkg.get("sys_name")) else "符合要求")
    setv(ws, "G16", "符合要求" if any(is_stainless(w.get("mat")) for w in welds) else "\\")
    # 宏 SyPressureNote：A17 备注附本包管线压力管道级别
    note = pressure_note(welds)
    if note:
        cell = ws["A17"]
        cell.value = s(cell.value) + note
        if len(note) > 700:
            cell.font = cell.font.copy(sz=8)
        elif len(note) > 500:
            cell.font = cell.font.copy(sz=9)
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
        row = 6 + (i % 19) + 31 * page
        base = re.sub(r"-\d+$", "", sn)
        lr = pkg_data.get_line(base)
        if page > 0 and (i % 19) == 0:
            copy_block(ws, 1, 31, 31 * page)
        setv(ws, f"A{row}", sn)
        # 设计压力优先管线级（AP 列之外的 AQ 管线设计压力），再回退试压包级
        setv(ws, f"C{row}", "/" if visual else (s(lr.get("design_press")) or s(pkg.get("design_press"))))
        setv(ws, f"D{row}", s(lr.get("design_temp")) or "/")
        setv(ws, f"E{row}", "/" if visual else ambient)
        setv(ws, f"F{row}", "/" if visual else s(pkg.get("medium")))
        setv(ws, f"H{row}", "/" if visual else ambient)
        setv(ws, f"J{row}", "/" if visual else s(pkg.get("test_press")))
        setv(ws, f"K{row}", "/" if visual else "10/30")
    last = len(lines) % 19
    if last:
        setv(ws, f"A{6 + last + 31 * (len(lines) // 19)}", "以下空白")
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
    if pages > 1:
        setv(ws2, "D2", f"共  {pages}  页   第  2  页")
    for p in range(2, pages):
        copy_block(ws2, 1, 18, 18 * (p - 1))
        setv(ws2, f"D{2 + 18 * (p - 1)}", f"共  {pages}  页   第  {p + 1}  页")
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
    if total < 12:
        setv(ws1, f"A{4 + total}", "以下空白")
    elif total > 12:
        k = (total - 12) % 15
        if k:
            setv(ws2, f"A{4 + k + 18 * ((total - 12) // 15)}", "以下空白")
    r1 = pp.save_out(wb1, "j4151", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    r2 = pp.save_out(wb2, "j4152", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    return {"key": "j415", "files": [r1, r2]}


def gen_g402(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """焊接接头报检检查记录：按 VBA 宏 G402 列位逐列填入。"""
    wb, ws = pp.tpl("g402")
    setv(ws, "K1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "K2", "单位工程名称：" + s(cfg.get("unit")))
    # 宏表头：C3 系统编号、F3 无损检测方法、L3 报检数量、N3 检测比例
    valid = [w for w in welds if s(w.get("weld_no"))]
    setv(ws, "C3", s(pkg.get("sys_no")))
    setv(ws, "L3", f"{len(valid)}个")
    setv(ws, "F3", nde_methods(welds))
    setv(ws, "N3", package_ratio_text(pkg["pkg_no"]))
    # 宏分页：每页 13 条，21 行一页（数据 6..18，签字 19..21），E2 编页码
    pages = max(1, (len(valid) + 12) // 13)
    setv(ws, "E2", f"共  {pages}  页   第  1  页")
    for p in range(1, pages):
        copy_block(ws, 1, 21, 21 * p)
        setv(ws, f"E{2 + 21 * p}", f"共  {pages}  页   第  {p + 1}  页")
    for i, w in enumerate(valid):
        row = 6 + (i % 13) + 21 * (i // 13)
        position = s(w.get("position"))
        fixed = position if cfg.get("use_position") else (
            "固定" if ("G" in s(w.get("weld_no")).upper() or "固定" in position) else "活动")
        od, wt = w.get("od"), w.get("wt")
        spec = f"Φ{od}*{wt}" if od else w.get("spec")
        setv(ws, f"A{row}", i + 1)
        setv(ws, f"B{row}", w.get("single_no") or w.get("line"))
        setv(ws, f"C{row}", w.get("weld_no"))
        setv(ws, f"D{row}", w.get("welder"))
        setv(ws, f"E{row}", spec)
        setv(ws, f"F{row}", w.get("mat"))
        setv(ws, f"H{row}", fixed)
        setv(ws, f"I{row}", weld_method(w, cfg))
        setv(ws, f"J{row}", w.get("weld_mat"))
        setv(ws, f"L{row}", w.get("preheat"))
        setv(ws, f"M{row}", "合格")
    last = len(valid) % 13
    if last:
        setv(ws, f"B{6 + last + 21 * (len(valid) // 13)}", "以下空白")
    return pp.save_out(wb, "g402", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)


def gen_j407(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """泄漏性及真空试验记录：仅对 need_leak=是 的管线填表。"""
    need = []
    for sn in pkg_lines(pkg, welds):
        base = re.sub(r"-\d+$", "", sn)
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
        row = 13 + (i % 15) + 34 * page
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
    """吹扫/清洗检验记录：严格按 VBA 宏分成吹扫、清洗两份 J408 表。"""
    lines = pkg_lines(pkg, welds)
    blow, clean = s(pkg.get("blow")) == "是", s(pkg.get("clean")) == "是"
    if not blow and not clean:
        return {"key": "j408", "skipped": "无需吹扫/清洗"}
    visual = s(pkg.get("pkg_type")) == "目测"
    ss = any(is_stainless(w.get("mat")) for w in welds)
    pages = max(1, (len(lines) + 15) // 16)
    results = []
    for is_blow, key, medium in (
        (True, "j408_blow", s(cfg.get("blow_medium")) or "/"),
        (False, "j408_clean", s(cfg.get("clean_medium")) or "/"),
    ):
        if is_blow and not blow:
            continue
        if not is_blow and not clean:
            continue
        wb, ws = pp.tpl("j408")
        setv(ws, "G1", "工程名称：" + s(cfg.get("project")))
        setv(ws, "G2", "单位工程名称：" + s(cfg.get("unit")))
        setv(ws, "B3", s(pkg.get("sys_name")))
        setv(ws, "G3", s(pkg.get("sys_no")))
        setv(ws, "G5", "/" if visual else "符合要求")
        setv(ws, "G6", "符合要求")
        setv(ws, "G7", "符合要求")
        # 宏：吹扫 G8="/"；清洗 G8 含不锈钢写"符合要求"，否则"\"
        setv(ws, "G8", "/" if is_blow else ("符合要求" if ss else "\\"))
        for p in range(1, pages):
            copy_block(ws, 1, 33, 33 * p)
        for i, sn in enumerate(lines):
            row = 10 + (i % 16) + 33 * (i // 16)
            base = re.sub(r"-\d+$", "", sn)
            lr = pkg_data.get_line(base)
            setv(ws, f"A{row}", sn)
            setv(ws, f"C{row}", s(lr.get("material")))
            setv(ws, f"E{row}", s(lr.get("op_medium")))
            setv(ws, f"G{row}", medium if is_blow else "/")
            setv(ws, f"H{row}", "/" if is_blow else medium)
        last = len(lines) % 16
        if last:
            setv(ws, f"A{10 + last + 33 * (len(lines) // 16)}", "以下空白")
        results.append(pp.save_out(wb, key, pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog))
    return {"key": "j408", "files": results}
