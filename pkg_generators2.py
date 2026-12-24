# -*- coding: utf-8 -*-
"""试压包资料表生成函数（第二批：统计类 + 委托单类）。"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

import pkg_data
import pressure_package as pp
from pkg_generators import (setv, s, num, copy_block, pkg_lines, is_stainless,
                            nde_batch, pct_norm, nde_methods)


def gen_j403(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """弹簧支吊架安装检验记录：从弹簧数据表（cfg.springs）按试压包筛选。"""
    springs = cfg.get("springs") or []
    if not springs:
        return {"key": "j403", "skipped": "未维护弹簧数据"}
    rows = [r for r in springs if s(r.get("pkg_no")) == pkg["pkg_no"]]
    if not rows:
        return {"key": "j403", "skipped": "该试压包无弹簧数据"}
    wb, ws = pp.tpl("j403")
    setv(ws, "G1", "工程名称：" + s(cfg.get("project")))
    setv(ws, "G2", "单位工程名称：" + s(cfg.get("unit")))
    pages = max(1, (len(rows) + 19) // 20)
    for p in range(1, pages):
        copy_block(ws, 1, 30, 30 * p)
    for i, r in enumerate(rows):
        page = i // 20
        row = 4 + (i % 20) + 30 * page
        disp = num(r.get("v_disp"), 0)
        setv(ws, f"A{row}", s(r.get("line_no")))
        setv(ws, f"C{row}", s(r.get("spring_no")))
        setv(ws, f"E{row}", s(r.get("structure")))
        setv(ws, f"F{row}", "向上" if disp >= 0 else "向下")
        setv(ws, f"G{row}", s(r.get("load_design")))
        setv(ws, f"H{row}", s(r.get("load_install")))
        setv(ws, f"I{row}", "合格")
    return pp.save_out(wb, "j403", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)


def _type_counts(welds):
    """按焊缝类型统计各检测方法数量（宏 RT_BW/UT_SW 等 12 项）。"""
    counts = {}
    for m in ("RT", "UT", "MT", "PT"):
        for t in ("BW", "SW", "OL"):
            counts[f"{m}_{t}"] = 0
    for w in welds:
        wt = s(w.get("weld_type")).upper()
        if wt not in ("BW", "SW", "OL"):
            wt = "BW"
        key_map = {"RT": ("rt1", "rt2"), "UT": ("ut",), "MT": ("mt",), "PT": ("pt",)}
        for m, flds in key_map.items():
            if any(s(w.get(fld)) for fld in flds):
                counts[f"{m}_{wt}"] += 1
    return counts


def gen_j412(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """无损检测结果汇总表：严格按 VBA 宏 J412-1/J412-2 列位填入。"""
    counts = _type_counts(welds)
    methods = []
    for m, label in (("RT", "射线检测"), ("PT", "渗透检测"), ("UT", "超声检测"), ("MT", "磁粉检测")):
        if sum(counts[f"{m}_{t}"] for t in ("BW", "SW", "OL")) > 0:
            methods.append(label)
    detail = [w for w in welds if w.get("rt1") or w.get("rt2") or w.get("ut") or w.get("mt") or w.get("pt")]
    if not detail and not methods:
        return {"key": "j412", "skipped": "无无损检测数据"}
    wb1, ws1 = pp.tpl("j4121")
    wb2, ws2 = pp.tpl("j4122")
    for ws in (ws1, ws2):
        setv(ws, "M1", "工程名称：" + s(cfg.get("project")))
        setv(ws, "M2", "单位工程名称：" + s(cfg.get("unit")))
    setv(ws1, "F4", "/".join(methods))
    setv(ws2, "F3", "/".join(methods))
    # 宏：H4 / H3 = 管线号，Q3 = 管道级别；A4/D4/A3/D3 是标签格，禁止写入
    setv(ws1, "H4", ",".join(pkg_lines(pkg, welds)))
    setv(ws2, "H3", ",".join(pkg_lines(pkg, welds)))
    # 宏 Q3 = 本包管线「管道级别」（参考数据 P 列，排除 "/"），不是焊口合格等级
    levels = []
    for row in pkg_data.lines_of_pkg(pkg["pkg_no"]):
        lv = s(pkg_data.get_line(row["line_no"]).get("line_level"))
        if lv and lv != "/" and lv not in levels:
            levels.append(lv)
    setv(ws1, "Q3", ",".join(levels))
    # 检测数量统计行 7-10（宏只写 B/E/F：对焊/角焊/支管连接）
    for ri, m in enumerate(("RT", "UT", "MT", "PT")):
        row = 7 + ri
        for col, t in (("B", "BW"), ("E", "SW"), ("F", "OL")):
            setv(ws1, f"{col}{row}", counts[f"{m}_{t}"] or "/")
    # 宏分页：前 5 条写 J412-1 行 13..17，其余写 J412-2 行 5 起、每页 14 条、18 行一页
    pages2 = max(1, (max(0, len(detail) - 5) + 13) // 14)
    setv(ws1, "F2", "共 %d 页   第 1 页" % (1 + (pages2 if len(detail) > 5 else 0)))
    for p in range(1, pages2):
        copy_block(ws2, 1, 18, 18 * p)
    for i, w in enumerate(detail):
        if i < 5:
            ws, row = ws1, 13 + i
        else:
            k = i - 5
            ws, row = ws2, 5 + 18 * (k // 14) + (k % 14)
        rt = s(w.get("rt1")) or s(w.get("ut"))
        pt = s(w.get("pt")) or s(w.get("mt"))
        req = s(w.get("rt1")) or s(w.get("ut")) or s(w.get("pt")) or s(w.get("mt"))
        setv(ws, f"A{row}", w.get("single_no") or w.get("line"))
        setv(ws, f"D{row}", w.get("weld_no"))
        setv(ws, f"E{row}", w.get("welder"))
        setv(ws, f"F{row}", nde_batch(req))
        if rt:
            setv(ws, f"G{row}", "合格")
            setv(ws, f"H{row}", rt)
        if pt:
            setv(ws, f"K{row}", "合格")
            setv(ws, f"L{row}", pt)
    if len(detail) < 5:
        setv(ws1, f"A{13 + len(detail)}", "以下空白")
    else:
        n = len(detail) - 5
        if n % 14:
            setv(ws2, f"A{5 + 18 * (n // 14) + (n % 14)}", "以下空白")
    r1 = pp.save_out(wb1, "j4121", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    r2 = pp.save_out(wb2, "j4122", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    return {"key": "j412", "files": [r1, r2]}


def gen_j413(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """无损检测数量统计表：严格按 VBA 宏 J413-1/J413-2 列位与分页填入。"""
    lines = pkg_lines(pkg, welds)
    if not lines:
        return {"key": "j413", "skipped": "无管线"}
    wb1, ws1 = pp.tpl("j4131")
    wb2, ws2 = pp.tpl("j4132")
    for ws in (ws1, ws2):
        setv(ws, "O1", "工程名称：" + s(cfg.get("project")))
        setv(ws, "O2", "单位工程名称：" + s(cfg.get("unit")))
    # 宏表头：E3 检测方法（按委托编号统计）、E2 页码
    setv(ws1, "E3", nde_methods(welds))
    # 宏：只统计检测比例不为 "/" 的管线；首页 10 条，续表每页 14 条
    need = [sn for sn in lines
            if s(pkg_data.get_line(re.sub(r"-\d+$", "", sn)).get("rt_ratio")) != "/"]
    if not need:
        return {"key": "j413", "skipped": "无需检测的管线"}
    pages2 = max(0, (len(need) - 10 + 13) // 14)
    pages = pages2 + 1
    setv(ws1, "E2", "共  %d  页   第  1  页" % pages)
    for p in range(1, pages):
        if p > 1:
            copy_block(ws2, 1, 19, 19 * (p - 1))
        setv(ws2, f"E{2 + 19 * (p - 1)}", "共  %d  页   第  %d  页" % (pages, p + 1))
    by_line = {}
    for w in welds:
        by_line.setdefault(w.get("single_no") or w.get("line"), []).append(w)
    for i, sn in enumerate(need):
        if i < 10:
            ws, row = ws1, 6 + i
        else:
            k = i - 10
            ws, row = ws2, 6 + (k % 14) + 19 * (k // 14)
        base = re.sub(r"-\d+$", "", sn)
        lr = pkg_data.get_line(base)
        sub = by_line.get(sn, [])
        by = {t: _type_counts([w for w in sub
                               if (s(w.get("weld_type")).upper() or "BW") == t])
              for t in ("BW", "SW", "OL")}
        setv(ws, f"A{row}", base)
        setv(ws, f"C{row}", sn)
        setv(ws, f"E{row}", pct_norm(lr.get("rt_ratio")) or lr.get("rt_ratio") or "/")
        bw, sw, ol = by["BW"], by["SW"], by["OL"]
        vals = {
            "F": sum(bw.values()), "G": bw["RT_BW"], "H": bw["UT_BW"],
            "I": bw["MT_BW"], "J": bw["PT_BW"],
            "K": sum(sw.values()), "L": sw["MT_SW"], "M": sw["PT_SW"],
            "N": sum(ol.values()), "O": ol["RT_OL"], "P": ol["UT_OL"],
            "Q": ol["MT_OL"], "R": ol["PT_OL"],
        }
        for col, v in vals.items():
            setv(ws, f"{col}{row}", v or "/")
        for col in ("S", "T", "U"):
            setv(ws, f"{col}{row}", "/")
    if len(need) < 10:
        setv(ws1, f"A{6 + len(need)}", "以下空白")
    else:
        n = len(need) - 10
        if n % 14:
            setv(ws2, f"A{6 + 19 * (n // 14) + (n % 14)}", "以下空白")
    r1 = pp.save_out(wb1, "j4131", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    r2 = pp.save_out(wb2, "j4132", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    return {"key": "j413", "files": [r1, r2]}


def gen_g414(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """检测委托单 G414：按 VBA 宏列位填入，按委托单编号分组。"""
    groups = {}
    for w in welds:
        no = w.get("rt1") or w.get("rt2") or pkg["pkg_no"]
        groups.setdefault(no, []).append(w)
    results = []
    for no, ws_data in groups.items():
        wb, ws = pp.tpl("g414")
        setv(ws, "K1", "工程名称：" + s(cfg.get("project")))
        setv(ws, "K2", "单位工程名称：" + s(cfg.get("unit")))
        # 宏表头：K3 委托单编号、B4 区号、L4 检测标准、H5 焊接方法、
        # L5 合格级别、L6 检测比例、C6 检测方法、H6 坡口形式
        setv(ws, "K3", no)
        setv(ws, "B4", s(cfg.get("area")))
        setv(ws, "L4", s(cfg.get("std")))
        setv(ws, "H5", "/".join(sorted({s(w.get("method")) for w in ws_data if s(w.get("method"))})))
        setv(ws, "L5", s(cfg.get("level")))
        setv(ws, "L6", s(cfg.get("ratio")))
        setv(ws, "C6", "RT" if not s(cfg.get("detect_type")) else s(cfg.get("detect_type")))
        setv(ws, "H6", "/".join(sorted({s(w.get("groove")) for w in ws_data if s(w.get("groove"))})))
        pages = max(1, (len(ws_data) + 16) // 17)
        for p in range(1, pages):
            copy_block(ws, 1, 28, 28 * p)
        for i, w in enumerate(ws_data):
            row = 8 + (i % 17) + 28 * (i // 17)
            od, wt = w.get("od"), w.get("wt")
            spec = f"Φ{od}x{wt}" if od else w.get("spec")
            setv(ws, f"A{row}", "/")
            setv(ws, f"B{row}", w.get("line"))
            setv(ws, f"F{row}", w.get("single_no") or "/")
            setv(ws, f"G{row}", w.get("weld_no"))
            setv(ws, f"H{row}", w.get("welder"))
            setv(ws, f"J{row}", spec)
            setv(ws, f"L{row}", w.get("mat"))
        folder = Path(out_dir) / "检测委托单"
        folder.mkdir(parents=True, exist_ok=True)
        safe_no = re.sub(r'[\\/:*?"<>|]', '_', str(no)) or pkg["pkg_no"]
        xlsx = folder / f"检测委托单_{safe_no}.xlsx"
        wb.save(xlsx)
        pdf = None
        if want_pdf and export_pdf:
            try:
                pdf = folder / f"检测委托单_{safe_no}.pdf"
                export_pdf(xlsx, pdf)
                if not pdf.exists():
                    pdf = None
            except Exception:
                pdf = None
        results.append({"xlsx": str(xlsx), "pdf": str(pdf) if pdf else None})
    return {"key": "g414", "files": results}


def gen_pwht(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """热处理委托单：按 VBA 宏列位填入。"""
    target = [w for w in welds if s(w.get("heat")).upper() in ("Y", "S", "是") or w.get("pwht")]
    if not target:
        return {"key": "pwht", "skipped": "无热处理焊口"}
    wb, ws = pp.tpl("pwht")
    # 宏表头：C2 工程名、C3 委托单编号、K3 委托日期、C7 测温数量、
    # K4 焊口规格、K5 焊口材质、K7 焊接方法、G8 施工班组
    setv(ws, "C2", s(cfg.get("project")))
    setv(ws, "C3", "PWHT-" + pkg["pkg_no"])
    setv(ws, "K3", s(cfg.get("date")))
    setv(ws, "C7", num(cfg.get("temp_points"), 1))
    specs = sorted({f"Φ{w.get('od')}x{w.get('wt')}" if w.get("od") else s(w.get("spec"))
                    for w in target if (w.get("od") or s(w.get("spec")))})
    setv(ws, "K4", ",".join(specs))
    setv(ws, "K5", ",".join(sorted({s(w.get("mat")) for w in target if s(w.get("mat"))})))
    setv(ws, "K7", "/".join(sorted({s(w.get("method")) for w in target if s(w.get("method"))})))
    setv(ws, "G8", s(cfg.get("team")))
    pages = max(1, (len(target) + 16) // 17)
    for p in range(1, pages):
        copy_block(ws, 1, 29, 29 * p)
    for i, w in enumerate(target):
        row = 10 + (i % 17) + 29 * (i // 17)
        setv(ws, f"A{row}", i + 1)
        setv(ws, f"B{row}", w.get("line"))
        setv(ws, f"G{row}", w.get("single_no") or w.get("line"))
        setv(ws, f"H{row}", w.get("weld_no"))
        setv(ws, f"J{row}", w.get("welder"))
    r = pp.save_out(wb, "pwht", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    return {"key": "pwht", "files": [r]}
