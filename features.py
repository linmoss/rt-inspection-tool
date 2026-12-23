# -*- coding: utf-8 -*-
"""扩展功能：焊接记录、统计报表、Excel 单例与 PDF 快速导出。

字段列号沿用原 xlsm「焊缝信息」1-based 列号：
 A=1 平面图号  C=3 生成号  D=4 管线号  E=5 管线号+等级  F=6 管道等级
 G=7 焊口号  H=8 固定口  J=10 规格  K=11 吋径  L=12 材质  M=13 焊接类型
 N=14 探伤比例  O=15 热处理  P=16 日报焊工  Q=17 焊工辅助  R=18 焊接日期
 S=19 焊接位置  T=20 焊接方法  U=21 焊材牌号  V=22 预制安装  Z=26 一次结果
 AA=27 是否委托  AB=28 日期日  AC=29 实际预热  AQ=43 热处理报告号
"""
from __future__ import annotations

import copy
import datetime as dt
import threading
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.page import PageMargins

import sys as _sys
BASE = Path(getattr(_sys, "_MEIPASS", Path(__file__).resolve().parent))
WELD_REC_TPL = BASE / "assets" / "焊接记录模板.xlsx"
REPORT_TPL = BASE / "assets" / "template.xlsm"


# ---------------------------------------------------------------- Excel 单例
_EXCEL = None
_EXCEL_LOCK = threading.RLock()  # 可重入：export_pdf_fast 持锁时会再调 get_excel


def get_excel():
    """常驻 Excel 实例，避免每次导出都启停进程（实测单次启停约 6-13 秒）。"""
    global _EXCEL
    with _EXCEL_LOCK:
        if _EXCEL is None:
            import pythoncom
            import win32com.client as win32
            pythoncom.CoInitialize()
            app = win32.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            _EXCEL = app
        return _EXCEL


def export_pdf_fast(xlsx_path: Path, pdf_path: Path):
    """复用常驻 Excel 导出 PDF；失败时自动重启一次实例再试。"""
    import pythoncom
    pythoncom.CoInitialize()
    with _EXCEL_LOCK:
        for attempt in range(2):
            try:
                app = get_excel()
                wb = app.Workbooks.Open(str(Path(xlsx_path).resolve()), UpdateLinks=0, ReadOnly=True)
                try:
                    wb.ExportAsFixedFormat(0, str(Path(pdf_path).resolve()))
                finally:
                    wb.Close(False)
                return True
            except Exception:
                if attempt == 0:
                    reset_excel()
                else:
                    raise


def reset_excel():
    global _EXCEL
    with _EXCEL_LOCK:
        if _EXCEL is not None:
            try:
                _EXCEL.Quit()
            except Exception:
                pass
            _EXCEL = None


# ---------------------------------------------------------------- 工具函数
def s(v):
    return "" if v is None else str(v).strip()


def num(v):
    t = s(v)
    if not t:
        return 0.0
    try:
        return float(t)
    except ValueError:
        return 0.0


def weld_cells(w):
    """从 welds.payload 还原 47 列 Cell 字典。"""
    import json
    try:
        d = json.loads(w.get("payload") or "{}")
    except Exception:
        d = {}
    return {int(k[1:]): v for k, v in d.items() if k.startswith("c")}


def get_col(w, n):
    return s(weld_cells(w).get(n))


def is_bw(w):
    return get_col(w, 13).upper() == "BW"


def gen_no(w):
    v = get_col(w, 3)
    if v:
        return v
    line = get_col(w, 4)
    return f"SC-{line}" if line else ""


def set_cell(ws, row, col, value):
    """写入单元格；若目标是合并区域的一部分，则写到该区域左上角，避免只读报错。"""
    c = ws.cell(row, col)
    if isinstance(c, MergedCell):
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= c.row <= rng.max_row and rng.min_col <= c.column <= rng.max_col:
                c = ws.cell(rng.min_row, rng.min_col)
                break
    c.value = value


def _add_merge_fast(ws, min_row, min_col, max_row, max_col):
    """直接登记合并区，跳过 ws.merge_cells() 的边框重算（_clean_merge_range）。"""
    ws.merged_cells.ranges.add(
        CellRange(min_col=min_col, min_row=min_row,
                  max_col=max_col, max_row=max_row)
    )


def fast_copy_sheet(wb, template, title):
    """快速克隆模板页，结果与 wb.copy_worksheet() 等价但快一个数量级。

    openpyxl 的 copy_worksheet 会对每个合并区调用 MergedCellRange._get_borders()
    重算边框（约 0.2s/页，356 页超过 70s）。这里直接复制单元格样式与合并区坐标。
    """
    ws = wb.create_sheet(title=title)
    for (r, c), cell in template._cells.items():
        if isinstance(cell, MergedCell):
            # MergedCell 构造不会自动登记到 ws._cells；必须显式登记，
            # 否则保存时这些格子消失，Excel 只能套用列默认样式 → 合并区边框断裂。
            nc = MergedCell(ws, row=r, column=c)
            ws._cells[(r, c)] = nc
        else:
            nc = ws.cell(row=r, column=c, value=cell.value)
        if cell.has_style:
            nc._style = copy.copy(cell._style)
    for k, dim in template.row_dimensions.items():
        ws.row_dimensions[k] = copy.copy(dim)
    for k, dim in template.column_dimensions.items():
        ws.column_dimensions[k] = copy.copy(dim)
    for attr in ("sheet_format", "sheet_properties", "page_margins",
                 "page_setup", "print_options"):
        setattr(ws, attr, copy.copy(getattr(template, attr)))
    for r in template.merged_cells.ranges:
        _add_merge_fast(ws, r.min_row, r.min_col, r.max_row, r.max_col)
    return ws


def copy_row_block(ws, src_start, src_end, dst_start):
    """整块复制若干行（值+样式+行高+合并），用于续表超过一页时追加新页。

    目标块始终在模板块下方，不改动源块，也不做无谓的 unmerge/merge 往返
    （旧版每加一页都要把 20 个合并区解掉再合回去，几百页时非常慢）。
    """
    n = src_end - src_start + 1
    shift = dst_start - src_start
    merges = [r for r in ws.merged_cells.ranges
              if r.min_row >= src_start and r.max_row <= src_end]
    max_col = ws.max_column  # 只算一次，避免每追加一页都全表扫描
    for i in range(n):
        sr, dr = src_start + i, dst_start + i
        for col in range(1, max_col + 1):
            s, d = ws.cell(sr, col), ws.cell(dr, col)
            d.value = s.value
            if s.has_style:
                d._style = copy.copy(s._style)
        ws.row_dimensions[dr].height = ws.row_dimensions[sr].height
    for r in merges:
        _add_merge_fast(ws, r.min_row + shift, r.min_col,
                        r.max_row + shift, r.max_col)


def fill_project_head(ws, row, project, unit):
    """工程名称/单位工程名称：保留模板标签文字与字体，仅把值写成楷体五号。"""
    from openpyxl.cell.rich_text import CellRichText, TextBlock, InlineFont
    from openpyxl.cell.rich_text import InlineFont as IF

    def fmt(cell_addr, label, value):
        cell = ws[cell_addr]
        old = str(cell.value or "")
        if old.startswith(label) and len(old) > len(label):
            tail_font = IF(rFont="楷体", sz=10.5)
            cell.value = CellRichText(
                TextBlock(IF(rFont="宋体", sz=10.5), label),
                TextBlock(tail_font, str(value or "")),
            )
        else:
            set_cell(ws, cell.row, cell.column, label + str(value or ""))

    fmt(f"K{row}", "工程名称：", project)
    fmt(f"K{row + 1}", "单位工程名称：", unit)


# ---------------------------------------------------------------- 焊接记录
WELD_MAP = {1: 1, 2: 7, 3: 16, 4: 10, 6: 12, 7: 19, 8: 20, 10: 21, 12: 29, 13: 18}
# 目标列: 源列  1管线号平面图号? VBA: A<-D(4); 这里按 VBA 逐项列在下方


# 用户精简数据库 AC(29) 是「检测方法」而非「实际预热温度」。双重兜底：
# 导入端已按表头清空 c29，这里再拦一次已知检测方法值，兼容旧库残留数据。
_DETECT_METHODS = {"RT", "UT", "MT", "PT", "TOFD", "目视", "射线", "超声", "磁粉", "渗透", "外观"}


def _preheat_of(d):
    v = s(d.get(29))
    return "" if (v.upper() in _DETECT_METHODS or v.startswith("#")) else v


def _fill_weld_sheet(ws, rows, cfg, progress=None, prog_lo=0.3, prog_hi=0.8):
    """把一条管线的焊口填入一个工作表（复用模板页结构）。返回页数。

    rows: 已解析的单元格字典列表（列号 -> 文本），避免逐格反复 json.loads。
    progress 回调参数为 0..1；prog_lo/prog_hi 用于多 sheet 时分配进度区间。
    """
    # 工程名称/单位工程名称按设置生成（第一页 K1/K2，续表页 K23/K24…）
    fill_project_head(ws, 1, cfg.get("project", ""), cfg.get("pipe", ""))

    # 合并单元格查找表：一次建好，避免每次写单元格都线性扫描 ws.merged_cells.ranges
    merge_map = {}
    for rng in ws.merged_cells.ranges:
        for rr in range(rng.min_row, rng.max_row + 1):
            for cc in range(rng.min_col, rng.max_col + 1):
                merge_map[(rr, cc)] = (rng.min_row, rng.min_col)

    def put(row, col, value):
        cell = ws.cell(row, col)
        if isinstance(cell, MergedCell):
            rr, cc = merge_map.get((row, col), (row, col))
            cell = ws.cell(rr, cc)
        cell.value = value

    def group_of(d):
        return s(d.get(5)) or s(d.get(4))

    # 每页容量：首页 11，续表 15；按「管线号+等级」分组换页
    page_rows = []
    cur = []
    page_idx = 0
    for w in rows:
        cap = 11 if page_idx == 0 else 15
        if cur and (len(cur) >= cap or group_of(w) != group_of(cur[0])):
            page_rows.append(cur)
            page_idx += 1
            cur = []
        cur.append(w)
    if cur:
        page_rows.append(cur)

    # 先把所有续表块从"干净的"模板块 23-43 一次性复制好，再逐页填数据。
    for pi in range(2, len(page_rows)):
        copy_row_block(ws, 23, 43, 23 + (pi - 1) * 21)
    for pi, page in enumerate(page_rows):
        if pi == 0:
            start_row = 7
            fill_project_head(ws, 1, cfg.get("project", ""), cfg.get("pipe", ""))
            head_row = 3  # 平面图号 N3
        else:
            base = 23 + (pi - 1) * 21
            start_row = base + 6     # 续表数据区 29 = 23+6
            fill_project_head(ws, base, cfg.get("project", ""), cfg.get("pipe", ""))
            head_row = base + 1      # 平面图号 N24 = 23+1

        for j, d in enumerate(page):
            a = start_row + j
            put(a, 1, s(d.get(4)))       # 管线号
            put(a, 2, s(d.get(7)))       # 焊口号
            put(a, 3, s(d.get(16)))      # 焊工号
            put(a, 4, s(d.get(10)))      # 规格
            put(a, 6, s(d.get(12)))      # 材质
            put(a, 7, s(d.get(19)))      # 位置
            put(a, 8, s(d.get(20)))      # 方法
            put(a, 10, s(d.get(21)))     # 焊材
            put(a, 12, _preheat_of(d))   # 实际预热温度℃
            date_raw = s(d.get(18))
            if "T" in date_raw:
                date_raw = date_raw.split("T")[0].replace("-", "/")
            put(a, 13, date_raw)
            if s(d.get(15)).upper() == "Y":
                put(a, 15, s(d.get(43)))
            put(head_row, 14, s(d.get(1)))  # 平面图号
        if progress:
            progress(prog_lo + (prog_hi - prog_lo) * (pi + 1) / len(page_rows))

    # 页边距按档案要求：上2.5cm，其余（下/左/右）2cm。
    ws.page_margins = PageMargins(left=2 / 2.54, right=2 / 2.54,
                                  top=2.5 / 2.54, bottom=2 / 2.54,
                                  header=1.3 / 2.54, footer=1.3 / 2.54)
    # 首页数据区 7-17 行行高压到 21.7（10.5pt 字完整显示）
    for r in range(7, 18):
        ws.row_dimensions[r].height = 21.7

    from openpyxl.worksheet.pagebreak import Break
    npages = len(page_rows)
    if npages == 1:
        ws.delete_rows(23, 21)
        ws.print_area = "A1:M22"
    else:
        for pi in range(1, npages):
            base = 23 + (pi - 1) * 21
            for r in range(base + 6, base + 21):
                ws.row_dimensions[r].height = 24
        last_row = 43 + (npages - 2) * 21
        ws.print_area = f"A1:M{last_row}"
        ws.row_breaks.brk = []
        for pi in range(1, npages):
            ws.row_breaks.append(Break(id=22 + (pi - 1) * 21))
    ws.print_title_rows = None
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.scale = None
    return npages


def _rename_sheet(ws, title):
    """Excel sheet 名限制 31 字符且不含 :\\/?*[]，做安全化处理。"""
    import re
    name = re.sub(r"[:\/?*\[\]]", "_", str(title or "Sheet"))[:31] or "Sheet"
    ws.title = name


def build_weld_record(gen, welds, out_path: Path, progress=None, settings=None):
    """兼容旧接口：按生成号筛选焊口，单 sheet 输出。"""
    rows = [weld_cells(w) for w in welds if gen_no(w) == gen]
    if not rows:
        raise ValueError(f"生成号 {gen} 没有匹配的焊口")
    wb = load_workbook(WELD_REC_TPL)
    ws = wb["Sheet1"]
    npages = _fill_weld_sheet(ws, rows, settings or {}, progress=progress)
    for name in list(wb.sheetnames):
        if name != ws.title:
            del wb[name]
    wb.save(out_path)
    return {"gen": gen, "weld_count": len(rows), "pages": npages}


def build_weld_records(lines, welds, out_path: Path, progress=None, settings=None):
    """按管线号批量生成焊接记录：一条管线一个 sheet。

    lines: 管线号列表；为空或包含 "__all__" 时表示全部管线（按数据库出现顺序）。
    返回 sheets 明细与总焊口数。
    """
    cfg = settings or {}
    # 一次遍历完成 JSON 解析 + 按管线分组。
    # 旧版在循环里反复 get_col(w,4)（每次都 json.loads），356 条管线 x 7046 焊口
    # 相当于 250 万次解析，是「生成全部焊接记录」慢的主因。
    rows_by_line = {}
    all_lines = []
    for w in welds:
        d = weld_cells(w)
        ln = s(d.get(4))
        if not ln:
            continue
        if ln not in rows_by_line:
            rows_by_line[ln] = []
            all_lines.append(ln)
        rows_by_line[ln].append(d)
    if not lines or "__all__" in lines:
        selected = all_lines
    else:
        wanted = set(lines)
        selected = [ln for ln in all_lines if ln in wanted]
    if not selected:
        raise ValueError("没有匹配的管线号")

    wb = load_workbook(WELD_REC_TPL)
    template = wb["Sheet1"]
    n = len(selected)

    # 关键：在填充任何一张表之前，先从"干净"模板复制出全部 sheet，
    # 否则后续复制会把已填数据/分页符带进下一张表。
    sheets = [template]
    for _ in range(1, n):
        sheets.append(fast_copy_sheet(wb, template, template.title))

    sheet_info = []
    total_pages = 0
    total_welds = 0
    final_titles = []
    for idx, line in enumerate(selected):
        ws = sheets[idx]
        _rename_sheet(ws, line)
        final_titles.append(ws.title)
        rows = rows_by_line.get(line, [])
        lo = 0.05 + 0.9 * idx / n
        hi = 0.05 + 0.9 * (idx + 1) / n
        npages = _fill_weld_sheet(ws, rows, cfg, progress=progress, prog_lo=lo, prog_hi=hi)
        sheet_info.append({"line": line, "weld_count": len(rows), "pages": npages})
        total_pages += npages
        total_welds += len(rows)

    # 删除模板里空的 Sheet2/Sheet3（按最终真实 sheet 名判断）
    keep = set(final_titles)
    for name in list(wb.sheetnames):
        if name not in keep:
            del wb[name]

    wb.save(out_path)
    return {"lines": selected, "weld_count": total_welds,
            "pages": total_pages, "sheets": sheet_info}


# ---------------------------------------------------------------- 统计报表
THIN = Side(style="thin", color="AAB2BD")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
HEAD_FONT = Font(bold=True, color="FFFFFF", size=10)


def _style_sheet(ws, widths):
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    for cell in ws[1]:
        if cell.value is not None:
            cell.fill = HEAD_FILL
            cell.font = HEAD_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 34
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=len(widths)):
        for cell in row:
            cell.border = BORDER
            if cell.row > 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "B2"


def _detect_rows(welds):
    """日报明细：按 日期 x (焊工号+工作内容) 汇总吋径。"""
    agg = {}
    for w in welds:
        c = w.get("payload") or ""
        d = weld_cells(w)
        date = s(d.get(18))
        welder = s(d.get(16)) or s(d.get(17))
        work = s(d.get(22)) or "安装"
        key = (date, welder, work)
        agg[key] = agg.get(key, 0.0) + num(d.get(11))
    out = []
    for (date, welder, work), val in sorted(agg.items(), key=lambda kv: (kv[0][0], kv[0][1])):
        if date or welder:
            if "T" in date:
                date = date.split("T")[0].replace("-", "/")
            out.append((date, welder, work, round(val, 2)))
    return out


def _match_pick(value, picked):
    """选中列表为空=不过滤(全部)；否则精确匹配，兼容手输时带空格。"""
    if not picked:
        return True
    v = s(value)
    return v in {s(x) for x in picked}


def build_reports(welds, out_path: Path, picks=None, progress=None):
    """生成统计报表工作簿。

    picks: dict，每张表各自选中的管线号列表，空列表=全部：
      detect  -> 探伤详情按 管线号+等级(E列)
      socket  -> 承插焊探伤详情按 管线号(D列)
      package -> 试压包详情按 生成号(C列)
      daily   -> 日报按 管线号(D列)
    """
    picks = picks or {}
    pk_detect = picks.get("detect") or []
    pk_socket = picks.get("socket") or []
    pk_package = picks.get("package") or []
    pk_daily = picks.get("daily") or []

    wb = Workbook()
    wb.remove(wb.active)

    def g(w, n):
        return get_col(w, n)

    heads = ["管线号+等级", "500以上大口", "500以下焊口", "总吋径", "未完吋径",
             "对焊口数量", "大口数量", "探伤比例", "应探伤数量", "委托数量",
             "委托固定口", "固定口比例", "不合格数量", "焊工数量", "还需下委托"]
    made = []

    # --- 探伤详情：按 管线号+等级(E) 分组，仅 BW ---
    src = [w for w in welds if is_bw(w) and _match_pick(g(w, 5) or g(w, 4), pk_detect)]
    groups = {}
    for w in src:
        k = g(w, 5) or g(w, 4)
        if k:
            groups.setdefault(k, []).append(w)
    if pk_detect or groups:
        ws = wb.create_sheet("探伤详情")
        ws.append(heads)
        for k, rows in sorted(groups.items()):
            big = sum(1 for w in rows if num(g(w, 11)) >= 20)
            small = sum(1 for w in rows if num(g(w, 11)) < 20)
            total = sum(num(g(w, 11)) for w in rows)
            undone = sum(num(g(w, 11)) for w in rows if not g(w, 18))
            ratio = num(g(rows[0], 14))
            delegated = [w for w in rows if g(w, 27) == "Y"]
            fixed = sum(1 for w in delegated if g(w, 22) == "安装")
            should = (len(rows) - big) * ratio + big
            fail = sum(1 for w in delegated if "不合格" in g(w, 26))
            welders = len({g(w, 17) for w in rows if g(w, 17)})
            ws.append([k, big, small, round(total, 2), round(undone, 2), len(rows), big,
                       ratio, round(should, 2), len(delegated), fixed,
                       round(fixed / len(delegated), 2) if delegated else 0,
                       fail, welders, round(should - len(delegated), 2)])
        _style_sheet(ws, [20, 12, 12, 10, 10, 11, 10, 10, 11, 10, 11, 11, 11, 10, 12])
        made.append("探伤详情")

    # --- 承插焊探伤详情：按 管线号(D) 分组，全部焊口 ---
    src2 = [w for w in welds if _match_pick(g(w, 4), pk_socket)]
    sw_groups = {}
    for w in src2:
        k = g(w, 4)
        if k:
            sw_groups.setdefault(k, []).append(w)
    if pk_socket or sw_groups:
        ws2 = wb.create_sheet("承插焊探伤详情")
        ws2.append(heads)
        for k, rows in sorted(sw_groups.items()):
            big = sum(1 for w in rows if num(g(w, 11)) >= 20)
            small = sum(1 for w in rows if num(g(w, 11)) < 20)
            total = sum(num(g(w, 11)) for w in rows)
            undone = sum(num(g(w, 11)) for w in rows if not g(w, 18))
            bwc = [w for w in rows if is_bw(w)]
            delegated = [w for w in bwc if g(w, 27) == "Y"]
            fixed = sum(1 for w in bwc if g(w, 8) == "Y" and g(w, 27) == "Y")
            should = len(bwc)
            fail = sum(1 for w in bwc if "不合格" in g(w, 26))
            welders = len({g(w, 17) for w in bwc if g(w, 17)})
            ws2.append([k, big, small, round(total, 2), round(undone, 2), len(bwc), big, 1,
                        should, len(delegated), fixed,
                        round(fixed / len(delegated), 2) if delegated else 0,
                        fail, welders, round(should - len(delegated), 2)])
        _style_sheet(ws2, [20, 12, 12, 10, 10, 11, 10, 10, 11, 10, 11, 11, 11, 10, 12])
        made.append("承插焊探伤详情")
    if progress:
        progress(0.6)

    # --- 试压包详情：按 生成号(C) 分组 ---
    src3 = [w for w in welds if _match_pick(gen_no(w), pk_package)]
    pk = {}
    for w in src3:
        k = gen_no(w)
        if k:
            pk.setdefault(k, []).append(w)
    if pk_package or pk:
        ws3 = wb.create_sheet("试压包详情")
        ws3.append(["试压包号/生成号", "总吋径量", "未完吋径量", "焊口数", "完成率"])
        for k, rows in sorted(pk.items()):
            total = sum(num(g(w, 11)) for w in rows)
            undone = sum(num(g(w, 11)) for w in rows if not g(w, 18))
            done = sum(1 for w in rows if g(w, 18))
            ws3.append([k, round(total, 2), round(undone, 2), len(rows),
                        round(done / len(rows), 2) if rows else 0])
        _style_sheet(ws3, [22, 12, 12, 10, 10])
        made.append("试压包详情")

    # --- 日报：日期 x 焊工 x 工作内容 ---
    src4 = [w for w in welds if _match_pick(g(w, 4), pk_daily)]
    if pk_daily or src4:
        ws4 = wb.create_sheet("日报")
        ws4.append(["焊接日期", "焊工号", "工作内容", "完成量（吋径）"])
        for row in _detect_rows(src4):
            ws4.append(list(row))
        total = sum(num(g(w, 11)) for w in src4)
        done = sum(num(g(w, 11)) for w in src4 if g(w, 18))
        ws4.append([])
        ws4.append(["合计", "", "总量/完成", f"{round(total,2)} / {round(done,2)}"])
        _style_sheet(ws4, [16, 20, 16, 16])
        made.append("日报")
    if progress:
        progress(0.85)

    wb.save(out_path)
    return {"sheets": len(made), "报表": "、".join(made) if made else "无数据",
            "探伤详情": len(groups), "承插焊探伤详情": len(sw_groups),
            "试压包详情": len(pk), "日报": len(_detect_rows(src4))}
