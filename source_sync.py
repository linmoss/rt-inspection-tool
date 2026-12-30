# -*- coding: utf-8 -*-
"""把软件台账中的 RT 委托编号回写到源文件 Excel。

直接改 xlsx/xlsm 包内 XML，不动 VBA、外部链接、数据验证、条件格式、样式与公式，
也不经过 Excel/WPS COM（本机 COM 实际是 WPS，另存会破坏外部链接与样式）。
"""
import html
import os
import re
import shutil
import zipfile
from pathlib import Path

CELL_RE = re.compile(r'<c\s+([^>]*?)(?:/>|>.*?</c>)', re.S)
ROW_RE = re.compile(r'<row\s+r="(\d+)"[^>]*?(?:/>|>.*?</row>)', re.S)
SI_RE = re.compile(r'<si>(.*?)</si>', re.S)
T_RE = re.compile(r'<t[^>]*>(.*?)</t>', re.S)


def col_to_idx(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def idx_to_col(n):
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _cell_text(attrs, body):
    t = re.search(r't="([^"]+)"', attrs)
    typ = t.group(1) if t else "n"
    if typ == "s":
        m = re.search(r'<v>(\d+)</v>', body or "")
        return ("s", int(m.group(1))) if m else ("s", None)
    if typ == "inlineStr":
        return ("str", "".join(T_RE.findall(body or "")))
    m = re.search(r'<v>(.*?)</v>', body or "", re.S)
    v = html.unescape(m.group(1)) if m else ""
    if typ == "str":
        return ("str", v)
    return ("n", v)


class SharedStrings:
    def __init__(self, xml_text):
        self.xml = xml_text
        self.items = []
        self.index = {}
        for si in SI_RE.findall(xml_text):
            text = "".join(html.unescape(x) for x in T_RE.findall(si))
            self.index.setdefault(text, len(self.items))
            self.items.append(text)
        m = re.search(r'<sst\b([^>]*)>', xml_text)
        self.attrs = m.group(1) if m else ""
        self.added = 0

    def get(self, idx):
        return self.items[idx] if idx is not None and 0 <= idx < len(self.items) else ""

    def add(self, text):
        if text in self.index:
            return self.index[text]
        idx = len(self.items)
        self.items.append(text)
        self.index[text] = idx
        self.added += 1
        return idx

    def to_xml(self):
        # 只追加本次新增的条目（self.items 末尾 self.added 个）
        new_si = "".join("<si><t>%s</t></si>" % html.escape(x) for x in self.items[-self.added:]) if self.added else ""
        out = self.xml
        if self.added:
            cm = re.search(r'\bcount="(\d+)"', self.attrs)
            um = re.search(r'\buniqueCount="(\d+)"', self.attrs)
            attrs = self.attrs
            if cm:
                attrs = attrs.replace(cm.group(0), 'count="%d"' % (int(cm.group(1)) + self.added), 1)
            if um:
                attrs = attrs.replace(um.group(0), 'uniqueCount="%d"' % len(self.items), 1)
            elif 'uniqueCount=' not in attrs:
                attrs += ' uniqueCount="%d"' % len(self.items)
            out = out.replace('<sst' + self.attrs + '>', '<sst' + attrs + '>', 1)
            out = out.replace('</sst>', new_si + '</sst>', 1)
        return out


def find_sheet_part(z, sheet_name="焊缝信息"):
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    relmap = dict(re.findall(r'<Relationship\s+Id="([^"]+)"[^>]*Target="([^"]+)"', rels))
    for m in re.finditer(r'<sheet\s+[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb):
        if m.group(1) == sheet_name:
            target = relmap.get(m.group(2), "")
            if target.startswith("/"):
                return target.lstrip("/")
            return "xl/" + target.lstrip("/")
    return None


def header_map(sheet_xml, ss):
    m = re.search(r'<row r="1"[^>]*>.*?</row>', sheet_xml, re.S)
    if not m:
        return {}
    cols = {}
    for cm in CELL_RE.finditer(m.group(0)):
        attrs, full = cm.group(1), cm.group(0)
        body = full[full.find(attrs) + len(attrs):]
        rm = re.search(r'r="([A-Z]+)1"', attrs)
        if not rm:
            continue
        kind, val = _cell_text(attrs, body)
        text = ss.get(val) if kind == "s" else str(val or "")
        if text:
            cols[text.strip()] = rm.group(1)
    return cols


def write_codes(path, updates, sheet_name="焊缝信息"):
    """updates: {src_row: {"rt1": "RT-001", "rt2": ""}}。返回 (changed_cells, cols)。"""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError("源文件不存在")
    # 提前检测 Excel 是否占用文件
    with open(path, "r+b"):
        pass

    zin = zipfile.ZipFile(path)
    entries = [(i, zin.read(i.filename)) for i in zin.infolist()]
    zin.close()
    parts = {i.filename: data for i, data in entries}

    ss = SharedStrings(parts["xl/sharedStrings.xml"].decode("utf-8"))
    sheet_part = find_sheet_part(zipfile.ZipFile(path), sheet_name)
    if not sheet_part or sheet_part not in parts:
        raise RuntimeError("源文件里找不到「%s」工作表" % sheet_name)
    sheet_xml = parts[sheet_part].decode("utf-8")
    hdr = header_map(sheet_xml, ss)
    col_rt1 = hdr.get("一次RT委托单编号")
    col_rt2 = hdr.get("二次RT委托单编号")
    if not col_rt1 and not col_rt2:
        raise RuntimeError("源文件表头缺少「一次RT委托单编号」/「二次RT委托单编号」列")
    # 按列字母整理每行要写入的值；列不存在时该字段忽略
    want = {}
    for row, vals in updates.items():
        d = {}
        if col_rt1 and "rt1" in vals:
            d[col_rt1] = str(vals["rt1"] or "")
        if col_rt2 and "rt2" in vals:
            d[col_rt2] = str(vals["rt2"] or "")
        if d:
            want[int(row)] = d
    if not want:
        return 0, {"rt1": col_rt1, "rt2": col_rt2}

    changed = 0

    def fix_row(m):
        nonlocal changed
        r = int(m.group(1))
        if r not in want:
            return m.group(0)
        row_xml = m.group(0)
        gt = row_xml.find(">")
        if gt < 0:
            return row_xml
        head, body = row_xml[:gt + 1], row_xml[gt + 1:]
        if body.endswith("</row>"):
            body, row_tail = body[:-6], "</row>"
        else:
            body, row_tail = "", ""
        targets = want[r]
        target_idx = {col_to_idx(c): c for c in targets}

        def fix_cell(cm):
            nonlocal changed
            attrs, full = cm.group(1), cm.group(0)
            rm = re.search(r'r="([A-Z]+)\d+"', attrs)
            if not rm:
                return full
            ci = col_to_idx(rm.group(1))
            if ci not in target_idx:
                return full
            val = targets[target_idx[ci]]
            kind, old = _cell_text(attrs, full[full.find(attrs) + len(attrs):])
            old_text = ss.get(old) if kind == "s" else str(old or "")
            if old_text == val:
                return full
            sm = re.search(r'\bs="(\d+)"', attrs)
            s_attr = (' s="%s"' % sm.group(1)) if sm else ""
            ref = "%s%d" % (rm.group(1), r)
            if val == "":
                changed += 1
                return '<c r="%s"%s/>' % (ref, s_attr)
            idx = ss.add(val)
            changed += 1
            return '<c r="%s"%s t="s"><v>%d</v></c>' % (ref, s_attr, idx)

        body = CELL_RE.sub(fix_cell, body)
        # 补建缺失的单元格
        present = {col_to_idx(x.group(1)) for x in re.finditer(r'<c r="([A-Z]+)\d+"', body)}
        for ci in sorted(set(target_idx) - present):
            col = idx_to_col(ci)
            val = targets[target_idx[ci]]
            if val == "":
                continue
            idx = ss.add(val)
            cell = '<c r="%s%d" t="s"><v>%d</v></c>' % (col, r, idx)
            insert_at = len(body)
            for cm in CELL_RE.finditer(body):
                rm = re.search(r'r="([A-Z]+)\d+"', cm.group(1))
                if rm and col_to_idx(rm.group(1)) > ci:
                    insert_at = cm.start()
                    break
            body = body[:insert_at] + cell + body[insert_at:]
            changed += 1
        return head + body + row_tail

    new_sheet = ROW_RE.sub(fix_row, sheet_xml)
    parts[sheet_part] = new_sheet.encode("utf-8")
    parts["xl/sharedStrings.xml"] = ss.to_xml().encode("utf-8")
    if changed == 0:
        return 0, {"rt1": col_rt1, "rt2": col_rt2}

    tmp = path.with_name(path.name + ".rt_sync.tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in entries:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, parts[info.filename])
    try:
        os.replace(tmp, path)
    except PermissionError:
        if tmp.exists():
            tmp.unlink()
        raise PermissionError("源文件被 Excel 占用，请关闭 Excel 后再设置编号")
    return changed, {"rt1": col_rt1, "rt2": col_rt2}
