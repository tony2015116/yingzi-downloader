# -*- coding: utf-8 -*-
"""yz_xlsx 与 openpyxl 逐格核对：读出的值、类型、每行长度、缺失的行，以及追加列后的结果。"""

import datetime
import os
import random
import re
import shutil
import sys
import zipfile

import openpyxl
import pytest
from openpyxl.styles import Font, PatternFill, Alignment

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_xlsx  # noqa: E402


def openpyxl_rows(path):
    return list(yz_xlsx._openpyxl_rows(path))


def same(a, b):
    """逐行比较，类型也要一致（1 和 1.0、True 和 1 不算相同）。"""
    assert len(a) == len(b), (len(a), len(b))
    for i, (x, y) in enumerate(zip(a, b), 1):
        assert type(x) is type(y) and len(x) == len(y), (i, x, y)
        for j, (u, v) in enumerate(zip(x, y), 1):
            assert type(u) is type(v) and u == v, (i, j, u, v)


def styled_book(path):
    """openpyxl 生成的工作簿：里面有日期、自定义日期、时长格式，返回各格式在工作表 XML 里的 s 编号。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "数据"
    ws["A1"] = datetime.datetime(2026, 6, 1)
    ws["B1"] = datetime.datetime(2026, 6, 2)
    ws["B1"].number_format = "yyyy/mm/dd"
    ws["C1"] = datetime.timedelta(hours=30)
    ws["C1"].number_format = "[h]:mm:ss"
    ws["D1"] = 1.5
    ws["D1"].number_format = "0.00"
    ws["E1"] = "表头"
    ws["E1"].font = Font(bold=True)
    ws["E1"].fill = PatternFill("solid", fgColor="DDEEFF")
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    styles = dict(re.findall(r'<c r="([A-E])1" s="(\d+)"', xml))
    return styles


def replace_parts(path, parts):
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for info in zi.infolist():
            zo.writestr(info, parts.pop(info.filename, None) or zi.read(info.filename))
        for name, body in parts.items():
            zo.writestr(name, body)
    os.replace(tmp, path)


SHEET_HEAD = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')


def with_sheet(tmp_path, name, rows_xml, shared=None, extra="", date1904=False):
    path = str(tmp_path / name)
    st = styled_book(path)
    parts = {"xl/worksheets/sheet1.xml": (SHEET_HEAD + '<dimension ref="A1"/><sheetData>' + rows_xml.format(**st)
                                          + "</sheetData>" + extra + "</worksheet>").encode()}
    if shared is not None:
        sst = ('<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/'
               f'spreadsheetml/2006/main" count="{len(shared)}" uniqueCount="{len(shared)}">' + "".join(shared) + "</sst>")
        parts["xl/sharedStrings.xml"] = sst.encode()
        with zipfile.ZipFile(path) as z:
            ct = z.read("[Content_Types].xml").decode()
            rels = z.read("xl/_rels/workbook.xml.rels").decode()
        if "sharedStrings" not in ct:
            parts["[Content_Types].xml"] = ct.replace("</Types>", '<Override PartName="/xl/sharedStrings.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>').encode()
            parts["xl/_rels/workbook.xml.rels"] = rels.replace("</Relationships>", '<Relationship Id="rIdS" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
                'Target="sharedStrings.xml"/></Relationships>').encode()
    if date1904:
        with zipfile.ZipFile(path) as z:
            wbx = z.read("xl/workbook.xml").decode()
        wbx = re.sub(r"<workbookPr[^>]*/>", '<workbookPr date1904="1"/>', wbx) if "<workbookPr" in wbx else \
            wbx.replace("<bookViews>", '<workbookPr date1904="1"/><bookViews>')
        parts["xl/workbook.xml"] = wbx.encode()
    replace_parts(path, parts)
    return path


SHARED = ["<si><t>场</t></si>", "<si><t></t></si>", "<si><t xml:space=\"preserve\"> 空格 </t></si>",
          "<si><r><t>粗</t></r><r><rPr><b/></rPr><t>体</t></r></si>",
          "<si><t>拼</t><rPh sb=\"0\" eb=\"1\"><t>pin</t></rPh></si>", "<si/>", "<si><t>a_x005F_x000D_b</t></si>"]

EDGE_ROWS = (
    '<row r="1"><c r="A1" t="s"><v>0</v></c></row>'                                   # 标题行：一格
    '<row r="2" spans="1:6"><c r="A2" t="inlineStr"><is><t>序号</t></is></c><c r="B2" t="s"><v>3</v></c>'
    '<c r="C2" t="inlineStr"><is><r><t>富</t></r><r><t>文本</t></r></is></c>'
    '<c r="D2" t="inlineStr"><is><t>拼</t><rPh sb="0" eb="1"><t>x</t></rPh></is></c><c r="F2" t="s"><v>4</v></c></row>'
    '<row r="3"><c r="A3" s="{A}"><v>46174</v></c><c r="B3" s="{B}"><v>46174.5</v></c><c r="C3" s="{C}"><v>1.25</v></c>'
    '<c r="D3" s="{D}"><v>2</v></c><c r="E3"><v>1E3</v></c><c r="F3"><v>-0.5</v></c></row>'
    '<row r="5"><c r="A5" t="b"><v>1</v></c><c r="B5" t="b"><v>0</v></c><c r="C5" t="e"><v>#N/A</v></c>'
    '<c r="D5" t="str"><f>A1</f><v>公式值</v></c><c r="E5"><f>1+1</f></c><c r="F5"><v></v></c></row>'
    '<row r="6"><c t="s"><v>1</v></c><c t="s"><v>2</v></c><c><v>7</v></c><c r="F6" t="inlineStr"><is><t/></is></c></row>'
    '<row r="7"/>'
    '<row><c r="B8" t="inlineStr"/><c r="C8" t="s"><v>5</v></c><c r="D8" t="s"><v>6</v></c></row>'
    '<row r="8"><c r="A8"><v>99</v></c></row>'                                          # 行号倒退：跳过
    '<row r="10"><c r="C10" t="d"><v>2026-06-01T08:30:00</v></c><c r="B10"><v>5</v></c></row>'  # 列倒序
)


def test_edge_cases(tmp_path):
    path = with_sheet(tmp_path, "edge.xlsx", EDGE_ROWS, SHARED,
                      extra='<mergeCells count="1"><mergeCell ref="A2:A3"/></mergeCells>')
    same(list(yz_xlsx._fast_rows(path)), openpyxl_rows(path))


def test_1904_dates(tmp_path):
    path = with_sheet(tmp_path, "m1904.xlsx", '<row r="1"><c r="A1" s="{A}"><v>100</v></c></row>', date1904=True)
    same(list(yz_xlsx._fast_rows(path)), openpyxl_rows(path))


def test_prefixed_namespace(tmp_path):
    path = str(tmp_path / "x.xlsx")
    styled_book(path)
    xml = ('<?xml version="1.0"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
           '<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>甲</x:t></x:is></x:c>'
           '<x:c r="B1"><x:v>3</x:v></x:c></x:row></x:sheetData></x:worksheet>')
    replace_parts(path, {"xl/worksheets/sheet1.xml": xml.encode()})
    same(list(yz_xlsx._fast_rows(path)), openpyxl_rows(path))


def real_export(path, n=2000, title=True, multi=True, seed=1):
    """像平台导出的文件：可选标题行、两级表头（合并单元格）、日期、数字、空行、共享字符串。"""
    rnd = random.Random(seed)
    wb = openpyxl.Workbook()
    ws = wb.active
    r = 1
    if title:
        ws.cell(1, 1, "母猪档案报表")
        r = 2
    heads = ["序号", "耳号", "场", "日期", "胎次", "体重", "状态", "备注"]
    for c, h in enumerate(heads, 1):
        ws.cell(r, c, h).font = Font(bold=True)
    if multi:
        for c in range(1, 9):
            ws.cell(r + 1, c, f"子{c}" if c > 5 else None)
            if c <= 5:
                ws.merge_cells(start_row=r, start_column=c, end_row=r + 1, end_column=c)
        r += 1
    for i in range(n):
        r += 1
        if i % 97 == 5:
            continue                                     # 空行
        ws.cell(r, 1, i + 1)
        ws.cell(r, 2, f"CN{100000 + i}")
        ws.cell(r, 3, rnd.choice(["龙马一场", "信宜场", " "]))
        ws.cell(r, 4, datetime.datetime(2026, 1, 1) + datetime.timedelta(days=i % 300)).number_format = "yyyy-mm-dd"
        ws.cell(r, 5, rnd.randint(1, 9))
        ws.cell(r, 6, round(rnd.uniform(100, 300), 2))
        ws.cell(r, 7, rnd.choice(["后备", "生产", None, ""]))
        if i % 10 == 0:
            ws.cell(r, 8, True)
    ws.column_dimensions["B"].width = 18
    wb.save(path)


@pytest.mark.parametrize("title,multi", [(True, True), (False, False), (True, False), (False, True)])
def test_export_like_files(tmp_path, title, multi):
    path = str(tmp_path / "e.xlsx")
    real_export(path, title=title, multi=multi)
    same(list(yz_xlsx._fast_rows(path)), openpyxl_rows(path))


def old_data_rows(path):
    """原来 yz_core.xlsx_data_rows 的算法（openpyxl）。"""
    head = []
    rows = openpyxl_rows(path)
    head = rows[:3]
    start = 2 if len(head) >= 2 and yz_xlsx.filled(head[0]) == 1 and yz_xlsx.filled(head[1]) >= 3 else 1
    he = max([b for a, b in yz_xlsx.merges(path) if a == start] + [start])
    return sum(1 for i, r in enumerate(rows, 1) if i > he and yz_xlsx.filled(r))


@pytest.mark.parametrize("title,multi", [(True, True), (False, False), (True, False), (False, True)])
def test_data_rows(tmp_path, title, multi):
    path = str(tmp_path / "e.xlsx")
    real_export(path, n=500, title=title, multi=multi)
    assert yz_xlsx.data_rows(path) == old_data_rows(path)


def test_unknown_file_falls_back(tmp_path):
    """sheet XML 解析不了时改用 openpyxl，结果不变。"""
    path = str(tmp_path / "e.xlsx")
    real_export(path, n=50)
    expected = openpyxl_rows(path)
    orig = yz_xlsx._fast_rows

    def broken(p):
        raise yz_xlsx.XlsxError("测试")
        yield  # noqa
    yz_xlsx._fast_rows = broken
    try:
        same(list(yz_xlsx.iter_rows(path)), expected)
    finally:
        yz_xlsx._fast_rows = orig


# ---------------------------------------------------------------- 追加列
def openpyxl_append(path, farm, stage, info_rows):
    """原来 task_sowfile 的做法（openpyxl 完整读写），用来对照。"""
    from copy import copy
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    header_end = 1
    for mr in ws.merged_cells.ranges:
        if mr.min_row == 1:
            header_end = max(header_end, mr.max_row)
    max_col = ws.max_column
    data_rows = [idx for idx, vals in enumerate(
        ws.iter_rows(min_row=header_end + 1, max_col=max_col, values_only=True), start=header_end + 1)
        if any(v not in (None, "") for v in vals)]
    src = ws.cell(1, max_col)
    for off, title in ((1, "场"), (2, "阶段类型")):
        c = ws.cell(1, max_col + off, title)
        if src.has_style:
            c.font, c.fill, c.border, c.alignment = copy(src.font), copy(src.fill), copy(src.border), copy(src.alignment)
        if header_end > 1:
            ws.merge_cells(start_row=1, start_column=max_col + off, end_row=header_end, end_column=max_col + off)
        ws.column_dimensions[c.column_letter].width = 16 if off == 1 else 20
    for r in data_rows:
        ws.cell(r, max_col + 1, farm)
        ws.cell(r, max_col + 2, stage)
    info = wb.create_sheet("下载信息")
    for row in info_rows:
        info.append(row)
    info.column_dimensions["A"].width = 16
    info.column_dimensions["B"].width = 28
    wb.save(path)
    return len(data_rows)


def full_values(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        out[ws.title] = ([[c.value for c in r] for r in ws.iter_rows()],
                         sorted(str(m) for m in ws.merged_cells.ranges),
                         {k: v.width for k, v in ws.column_dimensions.items() if v.customWidth})
    return wb.sheetnames, out


@pytest.mark.parametrize("multi", [False, True])
def test_append_columns_matches_openpyxl(tmp_path, multi):
    src = str(tmp_path / "src.xlsx")
    real_export(src, n=800, title=False, multi=multi)
    a, b = str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")
    shutil.copy(src, a)
    shutil.copy(src, b)
    info = [("项目", "内容"), ("场", "龙马一场"), ("文件数据行数", 792)]
    n_old = openpyxl_append(a, "龙马一场", "后备/生产阶段", info)

    rows = list(yz_xlsx.iter_rows(b))
    he = max([e for s, e in yz_xlsx.merges(b) if s == 1] + [1])
    targets = [i for i, r in enumerate(rows, 1) if i > he and yz_xlsx.filled(r)]
    n_new = yz_xlsx.append_columns(b, ["场", "阶段类型"], ["龙马一场", "后备/生产阶段"], targets, widths=[16, 20],
                                   info_sheet=("下载信息", info, {"A": 16, "B": 28}))
    assert n_new == n_old == len(targets)
    names_a, va = full_values(a)
    names_b, vb = full_values(b)
    assert names_a == names_b
    for name in names_a:
        cells_a, merges_a, widths_a = va[name]
        cells_b, merges_b, widths_b = vb[name]
        assert cells_a == cells_b, name
        assert merges_a == merges_b, name
        for col in ("I", "J") if name != "下载信息" else ("A", "B"):
            assert widths_a.get(col) == widths_b.get(col), (name, col)
    # 原有列宽保留、没有重叠的列定义
    with zipfile.ZipFile(b) as z:
        xml = z.read(yz_xlsx.first_sheet_path(z)).decode()
    cols = [(int(x), int(y)) for x, y in re.findall(r'<col min="(\d+)" max="(\d+)"', xml)]
    covered = [c for lo, hi in cols for c in range(lo, hi + 1)]
    assert len(covered) == len(set(covered))
    # 表头格式照第 1 行最后一列
    wb = openpyxl.load_workbook(b)
    ws = wb.worksheets[0]
    assert ws["I1"].font.b == ws["H1"].font.b


def test_append_splits_wide_col_range(tmp_path):
    """平台导出常把列宽写成一个覆盖很多列的范围：新列落在里面时要拆开，不能重叠。"""
    path = with_sheet(tmp_path, "w.xlsx", '<row r="1"><c r="A1" t="inlineStr"><is><t>甲</t></is></c>'
                      '<c r="B1" t="inlineStr"><is><t>乙</t></is></c></row><row r="2"><c r="A2"><v>1</v></c></row>')
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    xml = xml.replace("<sheetData>", '<cols><col min="1" max="50" width="12" customWidth="1"/></cols><sheetData>')
    replace_parts(path, {"xl/worksheets/sheet1.xml": xml.encode()})
    yz_xlsx.append_columns(path, ["场"], ["龙马一场"], [2], widths=[16])
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    cols = [(int(x), int(y)) for x, y in re.findall(r'<col min="(\d+)" max="(\d+)"', xml)]
    assert cols == [(1, 2), (3, 3), (4, 50)], cols
    ws = openpyxl.load_workbook(path).worksheets[0]
    assert ws["C1"].value == "场" and ws["C2"].value == "龙马一场"
    assert ws.column_dimensions["C"].width == 16 and ws.column_dimensions["A"].width == 12


FAST_EXACT_ROWS = (
    '<row r="1" spans="1:4" x14ac:dyDescent="0.25"><c r="A1" t="inlineStr"><is><t>A&amp;B &lt;C&gt; &#20013;</t></is></c>'
    '<c r="B1" t="s"><v>0</v></c>\n  <c r="C1"><f>SUM(1,2)</f><v>3</v></c><c r="D1"><f t="shared" si="0"/><v>4.5</v></c></row>\n'
    '<row r="2"><c r="A2" t="inlineStr"><is><t>第一行\r\n第二行</t></is></c><c r="B2" t="str"><v>x&quot;y</v></c></row>'
    '<row r="3"><c r="A3" t="inlineStr"><is><t xml:space="preserve">  两边空格  </t></is></c><c r="B3"/>'
    '<c r="C3" t="inlineStr"/><c r="D3" t="e"><v>#DIV/0!</v></c></row>'
    '<row r="4"><c r="A4" t="inlineStr"><v>不是内联</v></c><c r="B4" s="{A}"><f>TODAY()</f><v>46000</v></c></row>'
    '<row r="5"><c r="A5"><v>1</v><v>2</v></c><c r="B5" t="b"><v>1</v></c></row>'
    '<row r="6"><c r="A6" t="inlineStr"><is><t>a</t><t>b</t></is></c></row>'
)


def test_fast_and_exact_paths_agree(tmp_path):
    path = with_sheet(tmp_path, "fe.xlsx", FAST_EXACT_ROWS, ["<si><t>共享</t></si>"])
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    xml = xml.replace('xmlns:r=', 'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" xmlns:r=', 1)
    replace_parts(path, {"xl/worksheets/sheet1.xml": xml.encode()})
    same(list(yz_xlsx._fast_rows(path)), openpyxl_rows(path))


def test_many_rows_across_chunks(tmp_path):
    """大于一个读取块（4 MB）的工作表：行在块的边界被切开时结果不变。"""
    path = str(tmp_path / "big.xlsx")
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("s")
    for i in range(60000):
        ws.append([i, f"文字{i % 7}", i * 0.5, None if i % 11 else "", "x" * (i % 13)])
        if i % 5000 == 0:
            ws.append([])
    wb.save(path)
    same(list(yz_xlsx._fast_rows(path)), openpyxl_rows(path))
