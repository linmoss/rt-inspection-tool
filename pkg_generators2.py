# -*- coding: utf-8 -*-
"""试压包资料表生成函数（第二批：统计类 + 委托单类）。"""
from __future__ import annotations

import re
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

import pkg_data
import pressure_package as pp
from pkg_generators import setv, s, num, copy_block, pkg_lines, is_stainless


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
        key_map = {"rt1": "RT", "rt2": "RT", "ut": "UT", "mt": "MT", "pt": "PT"}
        for fld, m in key_map.items():
            if w.get(fld):
                counts[f"{m}_{wt}"] += 1
    return counts


def gen_j412(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """无损检测结果汇总表：统计数量 + 逐焊口明细（续表）。"""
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
    # 表头：区号/检测类别/管道编号/管道级别
    setv(ws1, "A4", s(cfg.get("area")))
    setv(ws1, "D4", s(cfg.get("category")))
    setv(ws1, "G4", ",".join(pkg_lines(pkg, welds)))
    levels = sorted(set(s(w.get("level")) for w in welds if s(w.get("level"))))
    setv(ws1, "Q3", ",".join(levels))
    setv(ws2, "A3", s(cfg.get("area")))
    setv(ws2, "D3", s(cfg.get("category")))
    setv(ws2, "H3", ",".join(pkg_lines(pkg, welds)))
    # 检测数量统计行 7-10（RT/UT/MT/PT × 对焊/角焊/支管/坡口）
    for ri, m in enumerate(("RT", "UT", "MT", "PT")):
        row = 7 + ri
        setv(ws1, f"A{row}", m)
        for col, t in (("B", "BW"), ("E", "SW"), ("F", "OL"), ("H", "OL")):
            setv(ws1, f"{col}{row}", counts[f"{m}_{t}"] or "/")
    # 续表明细
    pages = max(1, (len(detail) - 5 + 13) // 14) if detail else 1
    for p in range(1, pages):
        copy_block(ws2, 1, 18, 18 * p)
        setv(ws2, f"F{2 + 18 * p}", f"共 {pages} 页   第 {p + 1} 页")
    for i, w in enumerate(detail):
        row = 5 + i + 13 * (i // 14)
        setv(ws2, f"A{row}", w.get("single_no") or w.get("line"))
        setv(ws2, f"D{row}", w.get("weld_no"))
        setv(ws2, f"E{row}", w.get("welder"))
        setv(ws2, f"F{row}", w.get("rt1") or w.get("rt2"))
        setv(ws2, f"G{row}", s(w.get("rt_result1")) or "合格")
    r1 = pp.save_out(wb1, "j4121", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    r2 = pp.save_out(wb2, "j4122", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    return {"key": "j412", "files": [r1, r2]}


def gen_j413(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """无损检测数量统计表：按管线汇总各接头类型检测数量。"""
    lines = pkg_lines(pkg, welds)
    if not lines:
        return {"key": "j413", "skipped": "无管线"}
    wb1, ws1 = pp.tpl("j4131")
    wb2, ws2 = pp.tpl("j4132")
    for ws in (ws1, ws2):
        setv(ws, "O1", "工程名称：" + s(cfg.get("project")))
        setv(ws, "O2", "单位工程名称：" + s(cfg.get("unit")))
    setv(ws1, "A3", s(cfg.get("area")))
    setv(ws1, "C3", s(cfg.get("category")))
    setv(ws2, "A3", s(cfg.get("area")))
    setv(ws2, "C3", s(cfg.get("category")))
    for ws in (ws1, ws2):
        for i, sn in enumerate(lines):
            row = 6 + i
            if row > 20:
                break
            base = re.sub(r"-\d\d$", "", sn)
            lr = pkg_data.get_line(base)
            sub = [w for w in welds if (w.get("single_no") or w.get("line")) == sn]
            c = _type_counts(sub)
            total = sum(c.values())
            setv(ws, f"A{row}", sn)
            setv(ws, f"C{row}", ",".join(pkg_lines(pkg, welds))[:40])
            setv(ws, f"E{row}", s(lr.get("rt_ratio")) or s(cfg.get("ratio")))
            for col, key in (("F", "TOTAL"), ("G", "RT_BW"), ("H", "UT_BW"),
                             ("I", "MT_BW"), ("J", "PT_BW")):
                setv(ws, f"{col}{row}", total if key == "TOTAL" else (c[key] or "/"))
    r1 = pp.save_out(wb1, "j4131", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    r2 = pp.save_out(wb2, "j4132", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    return {"key": "j413", "files": [r1, r2]}


def gen_g414(pkg, welds, cfg, out_dir, want_pdf, export_pdf, prog=None):
    """检测委托单 G414：按委托单编号分组，一组一张。"""
    groups = {}
    for w in welds:
        no = w.get("rt1") or w.get("rt2") or pkg["pkg_no"]
        groups.setdefault(no, []).append(w)
    results = []
    for no, ws_data in groups.items():
        wb, ws = pp.tpl("g414")
        setv(ws, "K1", "工程名称：" + s(cfg.get("project")))
        setv(ws, "K2", "单位工程名称：" + s(cfg.get("unit")))
        setv(ws, "I3", no)
        setv(ws, "A4", s(cfg.get("area")))
        setv(ws, "J4", s(cfg.get("std")))
        setv(ws, "C5", s(cfg.get("category")) or "/")
        setv(ws, "J5", s(cfg.get("level")))
        setv(ws, "J6", s(cfg.get("ratio")))
        for i, w in enumerate(ws_data[:19]):
            row = 8 + i
            vals = [w.get("single_no") or w.get("line"), w.get("weld_no"), w.get("welder"),
                    w.get("spec"), w.get("mat")]
            for ci, v in enumerate(vals, 2):
                setv(ws, f"{get_column_letter(ci)}{row}", v)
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
    """热处理委托单：按热处理焊口分组生成。"""
    target = [w for w in welds if s(w.get("heat")).upper() in ("Y", "S", "是") or w.get("pwht")]
    if not target:
        return {"key": "pwht", "skipped": "无热处理焊口"}
    wb, ws = pp.tpl("pwht")
    setv(ws, "A2", "工程名称：" + s(cfg.get("project")))
    for i, w in enumerate(target[:15]):
        row = 9 + i
        vals = [w.get("single_no") or w.get("line"), w.get("weld_no"), w.get("spec"),
                w.get("mat"), "V", w.get("method"), w.get("welder")]
        for ci, v in enumerate(vals, 1):
            setv(ws, f"{get_column_letter(ci)}{row}", v)
    r = pp.save_out(wb, "pwht", pkg["pkg_no"], out_dir, want_pdf, export_pdf, prog)
    return {"key": "pwht", "files": [r]}
