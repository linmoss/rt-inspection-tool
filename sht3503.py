# -*- coding: utf-8 -*-
"""SH/T 3503 J412/J413 四张标准表生成。

方式：用 Word COM 打开用户提供的原始 .doc 模板，直接往表格单元格填数据，
再另存为 Word 并导出 PDF。版式 100% 保留原模板，不重画。
"""
import datetime as dt
import json
import os
import shutil
import subprocess
import threading
from pathlib import Path

import sys as _sys
BASE = Path(getattr(_sys, "_MEIPASS", Path(__file__).resolve().parent))
TPL_DIR = BASE / "assets"

# Word 模板文件名
TPL_FILES = {
    "J412-1": "SHT3503—J412-1管道无损检测结果汇总表.docx",
    "J412-2": "SHT3503—J412-2管道无损检测结果汇总表（续）.docx",
    "J413-1": "SHT3503—J413-1管道无损检测数量统计表.docx",
    "J413-2": "SHT3503—J413-2管道无损检测数量统计表（续）.docx",
}

_WORD_LOCK = threading.RLock()
_TABLE_TIMEOUT = 45  # 单张表最大生成秒数，超时后重启 Word 并重试一次


def _word_pids():
    """列出当前 WINWORD 进程号（Word.Application 的 Hwnd 在后期绑定下不可靠）。"""
    try:
        out = subprocess.check_output(
            ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
            text=True, encoding="utf-8", errors="ignore", timeout=10)
        pids = set()
        for line in out.splitlines():
            parts = line.split('","')
            if len(parts) >= 2:
                pid = parts[1].strip('"')
                if pid.isdigit():
                    pids.add(int(pid))
        return pids
    except Exception:
        return set()


def _pid_alive(pid):
    try:
        os.kill(pid, 0)
        return True
    except Exception:
        return False


def _watch_word(pids, stop_evt, timeout=45):
    """单表超时保护：只结束本次生成新建的 Word 进程，不碰用户自己打开的 Word。"""
    if stop_evt.wait(timeout):
        return
    for pid in pids or []:
        if _pid_alive(pid):
            try:
                os.kill(pid, 9)
            except Exception:
                pass


def _new_word(win32):
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    # 关闭可能弹出的提示/后台保存，减少 COM 卡死概率
    for name, value in (
        ("SaveNormalPrompt", False),
        ("WarnBeforeSavingPrintingSendingMarkup", False),
        ("BackgroundSave", False),
        ("SaveInterval", 0),
        ("ConfirmConversions", False),
    ):
        try:
            setattr(word.Options, name, value)
        except Exception:
            pass
    try:
        word.AutomationSecurity = 3  # 禁用宏
    except Exception:
        pass
    return word


def _clean_word_locks(out_dir):
    """清理本工具生成的 Word 临时锁文件（不碰用户自己的文档）。"""
    try:
        for p in Path(out_dir).glob("~$pl_*"):
            try:
                p.unlink()
            except Exception:
                pass
    except Exception:
        pass


# ------------------------------ 数据工具 ------------------------------
def _cells(w):
    try:
        return json.loads(w.get("payload") or "{}")
    except Exception:
        return {}


def g(c, n):
    v = c.get(f"c{n}")
    return "" if v is None else str(v).strip()


def _num(s):
    try:
        return float(str(s).strip())
    except Exception:
        return 0.0


def fmt_ratio(s):
    v = _num(s)
    if v <= 0:
        return ""
    if v > 1:
        v = v / 100.0
    return f"{v * 100:.0f}%"


def single_no(c):
    """包含的单线号：按用户要求填管线号(c4)。"""
    return g(c, 4) or g(c, 3)


def joint_kind(c):
    """接头类型：BW→对焊，其余按关键字归类。"""
    m = g(c, 13).upper()
    if "BW" in m:
        return "对焊"
    if any(k in m for k in ("SW", "FW", "角")):
        return "角焊"
    if "支" in m:
        return "支管"
    return "坡口"


def detect_method(c):
    m = g(c, 40).upper()
    for x in ("RT", "UT", "MT", "PT"):
        if x in m:
            return x
    if g(c, 25) or g(c, 31):
        return "RT"
    return "RT"


def is_fail(c):
    for n in (26, 32):
        if "不合格" in g(c, n) or "返修" in g(c, n):
            return True
    return False


def prepare(welds, lines):
    """按管线号取数，返回每条管线的明细与统计。"""
    want = set(lines)
    groups = {}
    for w in welds:
        c = _cells(w)
        ln = g(c, 4)
        if ln and (not want or ln in want):
            groups.setdefault(ln, []).append(c)
    out = []
    for ln in sorted(groups):
        rows = sorted(groups[ln], key=lambda c: (_num(g(c, 7)), g(c, 7)))
        stat = {}
        for c in rows:
            m, j = detect_method(c), joint_kind(c)
            d = stat.setdefault((m, j), {"total": 0, "fail": 0})
            d["total"] += 1
            if is_fail(c):
                d["fail"] += 1
        out.append({
            "line": ln,
            "rows": rows,
            "stat": stat,
            "ratio": fmt_ratio(rows[0].get("c14")) if rows else "",
        })
    return out


# ------------------------------ Word 填表工具 ------------------------------
def _cell_map(tb):
    """建立 (行,列) -> Cell 对象映射；合并单元格只落在起始格。"""
    m = {}
    for cell in tb.Range.Cells:
        m[(cell.RowIndex, cell.ColumnIndex)] = cell
    return m


def _widen_level_value(tb):
    """J412-1 管道级别值格太窄会把 GC2 折成竖排：从标签格借宽度，让值横排。"""
    try:
        label = tb.Cell(2, 7)
        value = tb.Cell(2, 8)
        if label.Width > 50 and value.Width < 25:
            label.Width = 38
            value.Width = 36
    except Exception:
        pass


def _set(cell, text):
    if cell is None:
        return
    cell.Range.Text = "" if text is None else str(text)
    if text is not None and str(text).strip():
        _set_font(cell)


def _font(rng, name="楷体", size=10.5):
    """把一段 Range 设为楷体五号（10.5pt）。"""
    try:
        f = rng.Font
        f.Name = name
        f.NameFarEast = name
        f.NameAscii = name
        f.Size = size
    except Exception:
        pass


def _set_font(cell, name="楷体", size=10.5):
    """整格设为楷体五号，仅用于模板原本为空、由我们填入的格子。"""
    if cell is None:
        return
    _font(cell.Range, name, size)


def _fill_project(cell, proj, unit):
    """只填工程名称/单位工程名称的值，保留模板自带标签及其字体。"""
    if cell is None:
        return
    def _after_label(label, value):
        if not value:
            return
        paras = cell.Range.Paragraphs
        # 从最后一段往前处理，避免前段插入文字后导致后段 Range 位置偏移
        for i in range(paras.Count, 0, -1):
            p = paras(i).Range
            t = p.Text
            # 标签须在段落开头：避免"工程名称："误匹配到"单位工程名称："
            if t.startswith(label):
                pos = p.Start + len(label)
                ins = cell.Range.Duplicate
                ins.SetRange(pos, pos)
                ins.Text = str(value)
                rr = cell.Range.Duplicate
                rr.SetRange(pos, pos + len(str(value)))
                _font(rr)
                return
    try:
        _after_label("单位工程名称：", unit)   # 后段先行
        _after_label("工程名称：", proj)
    except Exception:
        pass


def _set_page_no(doc, is_cont):
    """在标题格第二段写页码：主表"第 1 页 共 2 页"、续表"第 2 页 共 2 页"。"""
    try:
        para = doc.Tables(1).Cell(1, 2).Range.Paragraphs(2)
        r = para.Range.Duplicate
        r.MoveEnd(1, -1)  # wdCharacter=1，去掉段落结束符，保留段落本身
        r.Text = f"第 {2 if is_cont else 1} 页 共 2 页"
        _font(r)
    except Exception:
        pass


def _append_row(tb, like_row):
    """在指定行后追加一行（复制其格式），返回新行号。"""
    src = tb.Rows(like_row)
    new = tb.Rows.Add(src)
    return new.Index


def _fill_head(cm, cfg, line, kind):
    """填表头公共区。行/列坐标按各模板固定结构。"""
    proj = cfg.get("project", "")
    std = cfg.get("std", "")
    unit = cfg.get("unit", "")  # 单位工程名称（页面输入或默认设置）

    if kind in ("J412-1", "J412-2", "J413-1", "J413-2"):
        # r1c3 = 工程名称：...\n单位工程名称：...
        _fill_project(cm.get((1, 3)), proj, unit)
    if kind == "J412-1":
        _set(cm.get((2, 2)), cfg.get("supervisor", ""))  # 监理单位
        _set(cm.get((2, 4)), cfg.get("builder", ""))     # 施工单位
        _set(cm.get((2, 6)), std)                        # 检测标准
        _set(cm.get((2, 8)), cfg.get("level", ""))       # 管道级别
        _set(cm.get((3, 2)), cfg.get("area", ""))        # 区号
        _set(cm.get((3, 4)), cfg.get("category", ""))    # 检测类别号
        _set(cm.get((3, 6)), line)                       # 管道编号
    elif kind == "J412-2":
        _set(cm.get((2, 2)), cfg.get("area", ""))        # 区号
        _set(cm.get((2, 4)), cfg.get("category", ""))    # 检测类别号
        _set(cm.get((2, 6)), line)                       # 管道编号
    elif kind == "J413-1":
        _set(cm.get((2, 2)), cfg.get("area", ""))        # 区号
        _set(cm.get((2, 4)), cfg.get("category", ""))    # 检测类别号
        _set(cm.get((2, 6)), cfg.get("tech", ""))        # 验收标准
        _set(cm.get((2, 8)), std)                        # 检测标准
        # 注意：(3,1) 是"管道编号"表头标签，切勿写入；管线号由 _fill_j413_row 写入数据行 r6c1
    elif kind == "J413-2":
        # 注意：(2,1) 是"管道编号"表头标签，切勿写入；管线号由 _fill_j413_row 写入数据行 r5c1
        pass


def _fill_j412_1(cm, tb, info, cfg):
    _fill_head(cm, cfg, info["line"], "J412-1")
    rows = info["rows"]
    stat = info["stat"]
    # 统计矩阵：r6-9 = RT/UT/MT/PT；c2-5 数量(对焊/角焊/支管/坡口)，c6-9 不合格
    # 模板里「—」表示该检测方法不适用该接头（如 RT/UT 不做角焊），保留不动；
    # 其余格子即使是 0 也要写出数字，不能留空。
    def put_stat(cell, value):
        if cell is None:
            return
        old = cell.Range.Text.replace("\r", "").replace("\x07", "").strip()
        if old == "—":
            return
        _set(cell, value)

    methods = ["RT", "UT", "MT", "PT"]
    for i, m in enumerate(methods):
        r = 6 + i
        for j, jn in enumerate(["对焊", "角焊", "支管", "坡口"]):
            d = stat.get((m, jn), {})
            put_stat(cm.get((r, 2 + j)), d.get("total", 0))
            put_stat(cm.get((r, 6 + j)), d.get("fail", 0))
    # 明细：r12 起，最多 5 行（r12-16）；不够则加行
    start = 12
    cap = 5
    for idx, c in enumerate(rows[:cap]):
        r = start + idx
        vals = [
            single_no(c), g(c, 7), g(c, 16), g(c, 25) or g(c, 30),
            "", "", "", "", g(c, 26) or g(c, 32), "", g(c, 38),
        ]
        for col, v in enumerate(vals, 1):
            _set(cm.get((r, col)), v)


def _fill_j412_2(cm, tb, info, cfg):
    _fill_head(cm, cfg, info["line"], "J412-2")
    rows = info["rows"][5:]  # 续表从第6条开始
    start, cap = 4, 15
    for idx, c in enumerate(rows[:cap]):
        r = start + idx
        vals = [
            single_no(c), g(c, 7), g(c, 16), g(c, 25) or g(c, 30),
            "", "", "", "", g(c, 26) or g(c, 32), "", g(c, 38),
        ]
        for col, v in enumerate(vals, 1):
            _set(cm.get((r, col)), v)


def _fill_j413_row(cm, r, info):
    """一条管线一行：管道编号 / 单线号 / 比例 / 各接头×方法合格数量。"""
    rows = info["rows"]
    stat = info["stat"]
    singles = []
    for c in rows:
        s = single_no(c)
        if s and s not in singles:
            singles.append(s)
    _set(cm.get((r, 1)), info["line"])
    _set(cm.get((r, 2)), "、".join(singles))
    _set(cm.get((r, 3)), info["ratio"])
    # c4-8 对焊总数/RT/UT/MT/PT；c9-11 角焊总数/MT/PT；
    # c12-16 支管总数/RT/UT/MT/PT；c17-19 坡口总数/MT/PT
    groups = [
        ("对焊", [4, 5, 6, 7, 8], ["RT", "UT", "MT", "PT"]),
        ("角焊", [9, 10, 11], ["MT", "PT"]),
        ("支管", [12, 13, 14, 15, 16], ["RT", "UT", "MT", "PT"]),
        ("坡口", [17, 18, 19], ["MT", "PT"]),
    ]
    for jn, cols, methods in groups:
        total = sum(d.get("total", 0) for (m, j), d in stat.items() if j == jn)
        _set(cm.get((r, cols[0])), total or "")
        for col, m in zip(cols[1:], methods):
            v = sum(d.get("total", 0) for (mm, j), d in stat.items() if j == jn and mm == m)
            _set(cm.get((r, col)), v or "")


def _fill_j413_1(cm, tb, info, cfg):
    _fill_head(cm, cfg, info["line"], "J413-1")
    _fill_j413_row(cm, 6, info)


def _fill_j413_2(cm, tb, info, cfg):
    _fill_head(cm, cfg, info["line"], "J413-2")
    _fill_j413_row(cm, 5, info)


FILLERS = {
    "J412-1": _fill_j412_1,
    "J412-2": _fill_j412_2,
    "J413-1": _fill_j413_1,
    "J413-2": _fill_j413_2,
}


def _fit_rows(cm, data_cells):
    """填入的数据单元格统一楷体五号字。"""
    for key in data_cells:
        c = cm.get(key)
        if c is not None:
            _set_font(c)


def _make_one(kind, info, cfg, out_doc, out_pdf, word, want_pdf=True):
    """打开原始模板 -> 填表 -> 另存 Word -> 按需导出 PDF。"""
    tpl = TPL_DIR / TPL_FILES[kind]
    if not tpl.exists():
        raise FileNotFoundError(f"模板缺失：{tpl}")
    work = out_doc.parent / ("_tpl_" + out_doc.name.replace(".", "_") + ".docx")
    shutil.copy(tpl, work)
    doc = None
    try:
        doc = word.Documents.Open(str(work.resolve()), ReadOnly=False,
                                  AddToRecentFiles=False, ConfirmConversions=False)
        tb = doc.Tables(1)
        # 关键：禁用表格自动适应窗口，按固定列宽排版。
        # 否则 Word 会按页边距把 714pt 的表格压到 666pt，右侧被挤掉、列对不齐。
        try:
            tb.AllowAutoFit = False
        except Exception:
            pass
        cm = _cell_map(tb)
        # 不再改单格宽度（会破坏标准列宽对齐）；GC2 已能在标准列宽下横排
        FILLERS[kind](cm, tb, info, cfg)
        # 标题栏页码：主表第1页、续表第2页，共2页
        _set_page_no(doc, kind.endswith("-2"))
        # 填入的值已在 _set() 里设为楷体五号，无需再逐格统一设置：
        # 既省去额外的 COM 往返，也不会改动模板原本空格/表头的字体。
        # 页边距按档案要求：上2.5cm，其余（下/左/右）2cm。
        # 用 Cm 点值精确设置，覆盖模板旧值，保证每次生成一致。
        ps = doc.PageSetup
        ps.TopMargin = 70.87    # 2.5 cm
        ps.BottomMargin = 56.69 # 2.0 cm
        ps.LeftMargin = 56.69  # 2.0 cm
        ps.RightMargin = 56.69 # 2.0 cm
        # 表格末尾的最后一个空段落若字号过大，会把签字栏挤到第二页形成空白页。
        # 经核对四个模板：表格外只有最后一段是空的，直接处理末尾即可。
        # 之前逐段遍历全文（170~381 段）做 COM 调用，耗时约 47 秒，是性能瓶颈。
        try:
            last = doc.Paragraphs(doc.Paragraphs.Count)
            if not last.Range.Information(12):  # 12 = wdWithInTable，表格内段落不动
                txt = last.Range.Text.replace("\r", "").replace("\x07", "").strip()
                if not txt:
                    last.Range.Font.Size = 1
        except Exception:
            pass
        doc.SaveAs(str(out_doc.resolve()), FileFormat=16)  # 16 = wdFormatXMLDocument (.docx)
        if want_pdf:
            doc.ExportAsFixedFormat(str(out_pdf.resolve()), 17)  # 17 = PDF
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if work.exists():
            try:
                work.unlink()
            except Exception:
                pass
        _clean_word_locks(out_doc.parent)


def generate(welds, lines, settings, out_dir, progress=None, want_pdf=True):
    """生成四张表 × (Word + 按需 PDF)。返回文件清单。"""
    import pythoncom
    import win32com.client as win32

    with _WORD_LOCK:
        out_dir = Path(out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        cfg = {
            "project": settings.get("project", ""),
            "unit": settings.get("pipe", ""),
            "owner": settings.get("owner", ""),
            "client": settings.get("client", ""),
            "std": settings.get("std", ""),
            "tech": settings.get("tech", ""),
            "supervisor": settings.get("supervisor", ""),  # 监理单位
            "builder": settings.get("builder", ""),        # 施工单位
            "level": settings.get("level", ""),            # 管道级别
            "area": settings.get("area", ""),              # 区号
            "category": settings.get("category", ""),      # 检测类别号
        }
        infos = prepare(welds, lines)
        if not infos:
            return {"ok": False, "error": "没有匹配到管线号的数据"}

        pythoncom.CoInitialize()
        word = None
        try:
            _clean_word_locks(out_dir)
            before_pids = _word_pids()
            word = _new_word(win32)
            pids = sorted(_word_pids() - before_pids)
            groups = []
            total = len(infos) * 4
            done = 0
            for info in infos:
                ln = info["line"]
                safe = "".join(ch if ch not in '\\/:*?"<>|' else "_" for ch in ln)
                base = f"{safe}_{stamp}"
                made = {}
                for kind in ("J412-1", "J412-2", "J413-1", "J413-2"):
                    out_doc = out_dir / f"{base}_{kind}.docx"
                    out_pdf = out_dir / f"{base}_{kind}.pdf"
                    # Word COM 偶发卡在 PDF 导出；单表超时后强杀本次实例并重建重试一次。
                    for attempt in range(2):
                        stop = threading.Event()
                        watcher = None
                        if pids:
                            watcher = threading.Thread(
                                target=_watch_word, args=(pids, stop, _TABLE_TIMEOUT),
                                daemon=True)
                            watcher.start()
                        try:
                            _make_one(kind, info, cfg, out_doc, out_pdf, word, want_pdf)
                            break
                        except Exception:
                            if attempt == 0:
                                try:
                                    word.Quit()
                                except Exception:
                                    pass
                                _clean_word_locks(out_dir)
                                before_pids = _word_pids()
                                word = _new_word(win32)
                                pids = sorted(_word_pids() - before_pids)
                                continue
                            raise
                        finally:
                            stop.set()
                    if want_pdf:
                        made[kind] = out_pdf.name
                    made[kind + "-doc"] = out_doc.name
                    done += 1
                    if progress:
                        progress(done / total)
                groups.append({
                    "line": ln, "count": len(info["rows"]),
                    "files": made,
                })
            return {"ok": True, "groups": groups}
        finally:
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
            _clean_word_locks(out_dir)
            pythoncom.CoUninitialize()


def shutdown():
    pass
