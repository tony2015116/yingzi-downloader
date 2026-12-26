# -*- coding: utf-8 -*-
"""
快速读取 / 修改平台导出的 xlsx（流式，不把整个表格建成对象）
================================================================
iter_rows(path)
    逐行读第一个工作表，结果与 openpyxl 的
        wb = load_workbook(path, read_only=True, data_only=True); ws = wb.worksheets[0]
        ws.reset_dimensions(); ws.iter_rows(values_only=True)
    完全相同（值、类型、日期、每行的长度、缺失的行），只是快很多：
    共享字符串、单元格格式（判断日期）仍由 openpyxl 解析，只有逐个单元格的部分换成 expat。
    读不了（格式不认识）时自动改用 openpyxl，结果不变。

append_columns(path, values, header, ...)
    在第一个工作表最右侧追加几列（母猪档案的「场」「阶段类型」），并可新增一个工作表，
    直接改工作表 XML，不整本载入；其余内容原样保留。

tests/test_xlsx.py 用 openpyxl 的结果逐格核对这两个函数。
"""

import io
import os
import re
import shutil
import tempfile
import zipfile
import xml.parsers.expat
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
SHARED_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
SHEET_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
WORKSHEET_REL = REL_NS + "/worksheet"

_COL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")


class XlsxError(Exception):
    pass


# =====================================================================
# 工作簿结构
# =====================================================================
def _part(base, target):
    """关系里的 Target（相对 base 所在目录，或以 / 开头的绝对路径）→ 压缩包里的路径。"""
    if target.startswith("/"):
        return target.lstrip("/")
    folder = base.rsplit("/", 1)[0] if "/" in base else ""
    parts = (folder + "/" + target if folder else target).split("/")
    out = []
    for p in parts:
        if p == "..":
            if out:
                out.pop()
        elif p and p != ".":
            out.append(p)
    return "/".join(out)


def _sheets(zf):
    """[(名称, sheetId, r:id, 压缩包内路径, 是否普通工作表)]，按工作簿中的顺序。"""
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    try:
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    except KeyError:
        rels = ET.Element("Relationships")
    targets = {r.get("Id"): (r.get("Target", ""), r.get("Type", "")) for r in rels}
    out = []
    sheets = wb.find(f"{{{MAIN_NS}}}sheets")
    for s in (sheets if sheets is not None else []):
        rid = s.get(f"{{{REL_NS}}}id")
        target, typ = targets.get(rid, ("", ""))
        out.append((s.get("name"), s.get("sheetId"), rid, _part("xl/workbook.xml", target) if target else "",
                    typ == WORKSHEET_REL))
    return out


def first_sheet_path(zf):
    for name, sid, rid, path, is_ws in _sheets(zf):
        if is_ws and path in zf.NameToInfo:
            return path
    raise XlsxError("找不到工作表")


def _epoch(zf):
    from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900
    pr = ET.fromstring(zf.read("xl/workbook.xml")).find(f"{{{MAIN_NS}}}workbookPr")
    flag = (pr.get("date1904") if pr is not None else None) or ""
    return CALENDAR_MAC_1904 if flag.lower() in ("1", "true") else CALENDAR_WINDOWS_1900


def _shared_strings(zf):
    """与 openpyxl 读取共享字符串的方式相同（openpyxl.reader.strings.read_string_table）。"""
    from openpyxl.reader.strings import read_string_table
    path = None
    try:
        ct = ET.fromstring(zf.read("[Content_Types].xml"))
        for o in ct.findall(f"{{{CT_NS}}}Override"):
            if o.get("ContentType") == SHARED_CT:
                path = o.get("PartName", "").lstrip("/")
                break
    except KeyError:
        pass
    path = path or "xl/sharedStrings.xml"
    if path not in zf.NameToInfo:
        return []
    with zf.open(path) as f:
        return read_string_table(f)


def _date_styles(zf):
    """哪些单元格格式（s 序号）表示日期 / 时长：与 openpyxl.styles.stylesheet.apply_stylesheet 相同。"""
    from openpyxl.styles.stylesheet import Stylesheet
    try:
        src = zf.read("xl/styles.xml")
    except KeyError:
        return set(), set()
    sheet = Stylesheet.from_tree(ET.fromstring(src))
    if not sheet.cell_styles:
        return set(), set()
    return set(sheet.date_formats), set(sheet.timedelta_formats)


# =====================================================================
# 逐行读取
# =====================================================================
def _col_index(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


def _cast_number(value):
    if "." in value or "E" in value or "e" in value:
        return float(value)
    return int(value)


class _SheetParser:
    """expat 解析工作表 XML。每读完一行，把 (行号, [(列号, 值), ...]) 放进 self.done。"""

    def __init__(self, shared, dates, deltas, epoch):
        self.shared, self.dates, self.deltas, self.epoch = shared, dates, deltas, epoch
        self.done = []
        self.row_no = 0
        self.col_no = 0
        self.cells = None
        self.cell = None
        self.in_is = False
        self.t_kind = None
        self.stack = []          # 当前单元格里的标签（不含 c 本身）
        self.text = None         # 正在收集的文字（v 或 is 里的 t）
        p = xml.parsers.expat.ParserCreate(namespace_separator="}")
        p.buffer_text = True
        p.StartElementHandler = self.start
        p.EndElementHandler = self.end
        p.CharacterDataHandler = self.chars
        self.parser = p

    @staticmethod
    def _local(tag):
        uri, _, local = tag.rpartition("}")
        return local if uri == MAIN_NS else None

    def start(self, tag, attrs):
        t = self._local(tag)
        if self.cells is not None and self.cell is not None:
            self.stack.append(t)
            if t == "v" and len(self.stack) == 1:
                self.text = []
            elif t == "t" and self.in_is:
                # is/t → 正文；is/r/t → 格式化片段；is/rPh/t（拼音）不算，与 openpyxl 的 Text.content 相同
                parent = self.stack[-2] if len(self.stack) >= 2 else None
                grand = self.stack[-3] if len(self.stack) >= 3 else None
                if parent == "is" or (parent == "r" and grand == "is"):
                    self.text = []
                    self.t_kind = "plain" if parent == "is" else "run"
            elif t == "is" and len(self.stack) == 1:
                self.in_is = True
                self.is_plain, self.is_runs = None, []
            return
        if t == "row":
            r = attrs.get("r")
            if r:
                try:
                    self.row_no = int(r)
                except ValueError:
                    v = float(r)
                    if not v.is_integer():
                        raise XlsxError(f"行号不正确：{r}")
                    self.row_no = int(v)
            else:
                self.row_no += 1
            self.col_no = 0
            self.cells = []
            self.cell = None
        elif t == "c" and self.cells is not None:
            self.cell = (attrs.get("t", "n"), attrs.get("r"), attrs.get("s", 0))
            self.v = None
            self.in_is = False
            self.stack = []

    def chars(self, data):
        if self.text is not None:
            self.text.append(data)

    def end(self, tag):
        t = self._local(tag)
        if self.cells is not None and self.cell is not None and self.stack:
            self.stack.pop()
            if t == "v" and not self.stack and self.text is not None:
                if self.v is None:                    # 多个 <v> 时与 openpyxl 一样取第一个
                    self.v = "".join(self.text)
                self.text = None
            elif t == "t" and self.text is not None:
                s = "".join(self.text)
                if self.t_kind == "plain":
                    self.is_plain = s                 # 多个 <t> 时 openpyxl 取最后一个
                else:
                    self.is_runs.append(s)
                self.text = None
            return
        if t == "c" and self.cell is not None:
            self.cells.append(self._cell())
            self.cell = None
        elif t == "row" and self.cells is not None:
            self.done.append((self.row_no, self.cells))
            self.cells = None

    def _cell(self):
        dtype, coord, style = self.cell
        if style:
            style = int(style)
        if coord:
            m = _COL_RE.match(coord)
            if not m:
                raise XlsxError(f"单元格位置不正确：{coord}")
            col = _col_index(m.group(1))
            self.col_no = col
        else:
            self.col_no += 1
            col = self.col_no
        if dtype == "inlineStr":
            value = None
            if self.in_is:
                plain = self.is_plain
                value = "".join(([plain] if plain is not None else []) + self.is_runs)
            return col, value
        value = self.v or None                      # 空的 <v/> 与没有 <v> 一样
        if value is None:
            return col, None
        if dtype == "n":
            value = _cast_number(value)
            if style in self.dates:
                from openpyxl.utils.datetime import from_excel
                try:
                    value = from_excel(value, self.epoch, timedelta=style in self.deltas)
                except (OverflowError, ValueError):
                    value = "#VALUE!"
        elif dtype == "s":
            value = self.shared[int(value)]
        elif dtype == "b":
            value = bool(int(value))
        elif dtype == "d":
            from openpyxl.utils.datetime import from_ISO8601
            value = from_ISO8601(value)
        return col, value


# 快速路径：平台导出的单元格几乎都是下面几种简单写法，用正则一次匹配（C 速度）。
# 一行里只要有一个单元格不是这几种写法（富文本、拼音、换行符、带前缀的标签……），这一行就交给上面的
# expat 解析器逐字解析，结果与 openpyxl 相同；所以快速路径只负责它确定能处理的写法。
_ROW_RE = re.compile(r"<row\b([^>]*?)(?:/>|>(.*?)</row>)", re.S)
_CELL_BODY = (r"(?:/>|>(?:<v>([^<]*)</v>|<is><t(?: xml:space=\"preserve\")?>([^<]*)</t></is>"
              r"|<f>[^<]*</f><v>([^<]*)</v>|<f\b[^>/]*/><v>([^<]*)</v>|)</c>)")
# 最常见的属性顺序 r、s、t（Excel、POI、EasyExcel、openpyxl 都这样写）：整行一次 findall
_CELL_RST = re.compile(r'<c r="([A-Z]{1,3})\d+"(?: s="(\d*)")?(?: t="(\w+)")?' + _CELL_BODY)
# 其他属性顺序或多余属性：逐个单元格匹配
_SIMPLE_CELL = re.compile(r"<c\b([^>/]*)" + _CELL_BODY)
_ATTR_R = re.compile(r'\br="([^"]*)"')
_ATTR_T = re.compile(r'\bt="([^"]*)"')
_ATTR_S = re.compile(r'\bs="([^"]*)"')
_SPACE = re.compile(r"\s*")
_COLS = {}


def _col_of(letters):
    c = _COLS.get(letters)
    if c is None:
        c = _COLS[letters] = _col_index(letters)
    return c


def _unescape(t):
    if "&" in t:
        import html
        return html.unescape(t)
    return t


class _FastSheet:
    def __init__(self, shared, dates, deltas, epoch, root_tag):
        self.shared, self.dates, self.deltas, self.epoch = shared, dates, deltas, epoch
        self.root_tag = root_tag            # 根元素的开始标签（带命名空间声明），交给 expat 的行用它包起来
        self.row_no = 0

    def rows(self, block):
        """解析一段 XML（只含完整的行），返回 [(行号, [(列号, 值), ...])]。"""
        out = []
        for m in _ROW_RE.finditer(block):
            attrs, body = m.group(1), m.group(2)
            r = _ATTR_R.search(attrs)
            if r:
                try:
                    self.row_no = int(r.group(1))
                except ValueError:
                    v = float(r.group(1))
                    if not v.is_integer():
                        raise XlsxError("行号不正确")
                    self.row_no = int(v)
            else:
                self.row_no += 1
            if not body:
                cells = []
            elif "\r" in body or "<![CDATA[" in body or "<!--" in body:
                cells = self._exact(m.group(0))
            else:
                cells = self._rst(body)
                if cells is None:
                    cells = self._simple(body)
                if cells is None:
                    cells = self._exact(m.group(0))
            out.append((self.row_no, cells))
        return out

    def _value(self, dtype, style, raw):
        if dtype == "n" or dtype == "":
            value = _cast_number(raw)
            if style and int(style) in self.dates:
                from openpyxl.utils.datetime import from_excel
                try:
                    value = from_excel(value, self.epoch, timedelta=int(style) in self.deltas)
                except (OverflowError, ValueError):
                    value = "#VALUE!"
            return value
        raw = _unescape(raw)
        if dtype == "s":
            return self.shared[int(raw)]
        if dtype == "b":
            return bool(int(raw))
        if dtype == "d":
            from openpyxl.utils.datetime import from_ISO8601
            return from_ISO8601(raw)
        return raw                                  # str、e 及不认识的类型：原样

    def _rst(self, body):
        found = _CELL_RST.findall(body)
        if not found or _CELL_RST.sub("", body).strip():
            return None
        cells = []
        cols = _COLS
        for letters, style, dtype, v, inline, fv1, fv2 in found:
            col = cols.get(letters) or _col_of(letters)
            if dtype == "inlineStr":
                if inline:
                    cells.append((col, _unescape(inline)))
                elif v:
                    cells.append((col, None))       # 只有 <v> 没有 <is>：openpyxl 给 None
                else:
                    return None                     # 空的 <is><t/></is> 与没有 <is> 在这里分不清：逐个匹配
                continue
            if inline:
                return None                         # 不是 inlineStr 却有 <is>，或内联文字：交给逐个匹配
            raw = v or fv1 or fv2
            cells.append((col, self._value(dtype, style, raw) if raw else None))
        return cells

    def _simple(self, body):
        cells, pos, col = [], 0, 0
        n = len(body)
        while pos < n:
            sp = _SPACE.match(body, pos).end()
            if sp >= n:
                break
            m = _SIMPLE_CELL.match(body, sp)
            if not m:
                return None
            pos = m.end()
            attrs = m.group(1)
            r = _ATTR_R.search(attrs)
            if r:
                mm = _COL_RE.match(r.group(1))
                if not mm:
                    return None
                col = _col_of(mm.group(1).upper())
            else:
                col += 1
            t = _ATTR_T.search(attrs)
            dtype = t.group(1) if t else "n"
            whole = m.group(0)
            has_is = "<is>" in whole
            if dtype == "inlineStr":
                cells.append((col, _unescape(m.group(3)) if has_is else None))
                continue
            if has_is:
                return None
            raw = m.group(2) or m.group(4) or m.group(5)
            st = _ATTR_S.search(attrs)
            cells.append((col, self._value(dtype, st.group(1) if st else "", raw) if raw else None))
        return cells

    def _exact(self, row_xml):
        sp = _SheetParser(self.shared, self.dates, self.deltas, self.epoch)
        sp.row_no = self.row_no - 1
        sp.parser.Parse(self.root_tag + b"<sheetData>" + row_xml.encode("utf-8") + b"</sheetData></worksheet>", True)
        if len(sp.done) != 1:
            raise XlsxError("行解析失败")
        return sp.done[0][1]


def _assemble(done, state):
    """按 openpyxl 的规则把解析好的行变成结果：补缺的行、跳过行号倒退的行、按最后一格定长度。"""
    for idx, cells in done:
        while state[0] < idx:
            state[0] += 1
            yield []
        if state[0] <= idx:
            state[0] += 1
            if not cells:
                yield ()
                continue
            width = cells[-1][0]
            row = [None] * width
            for c, v in cells:
                if 1 <= c <= width:
                    row[c - 1] = v
            yield tuple(row)


def _fast_rows(path):
    with zipfile.ZipFile(path) as zf:
        sheet = first_sheet_path(zf)
        shared = _shared_strings(zf)
        dates, deltas = _date_styles(zf)
        epoch = _epoch(zf)
        state = [1]
        with zf.open(sheet) as f:
            head = f.read(1 << 16)
            m = re.search(rb"<((\w+):)?worksheet\b[^>]*>", head)
            if not m or m.group(1) or re.search(rb"<\w+:sheetData\b", head):
                # 带前缀的命名空间：整个工作表用 expat
                sp = _SheetParser(shared, dates, deltas, epoch)
                data = head
                while True:
                    sp.parser.Parse(data, not data)
                    yield from _assemble(sp.done, state)
                    sp.done.clear()
                    if not data:
                        return
                    data = f.read(1 << 18)
            fast = _FastSheet(shared, dates, deltas, epoch, m.group(0))
            buf = head[m.end():]
            eof = False
            while True:
                if not eof:
                    chunk = f.read(1 << 22)
                    eof = not chunk
                    buf += chunk
                cut = len(buf) if eof else buf.rfind(b"</row>")
                if cut > 0:
                    if not eof:
                        cut += len(b"</row>")
                    yield from _assemble(fast.rows(buf[:cut].decode("utf-8")), state)
                    buf = buf[cut:]
                if eof:
                    return


def _openpyxl_rows(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        ws.reset_dimensions()
        for r in ws.iter_rows(values_only=True):
            yield r
    finally:
        wb.close()


def iter_rows(path):
    """逐行读取第一个工作表（结果同 openpyxl 只读模式 + reset_dimensions + values_only）。"""
    gen = _fast_rows(path)
    try:
        first = next(gen)
    except StopIteration:
        return
    except Exception:
        # 文件结构不认识：整个改用 openpyxl（还没有交出任何一行，结果不会混用两种方式）
        yield from _openpyxl_rows(path)
        return
    yield first
    yield from gen


def read_rows(path):
    return list(iter_rows(path))


def filled(row):
    return sum(1 for v in row if v not in (None, ""))


# =====================================================================
# 合并单元格 / 表头 / 数据行数
# =====================================================================
_MERGE_RE = re.compile(rb'<(?:\w+:)?mergeCell\b[^>]*\bref="\$?[A-Za-z]{1,3}\$?(\d+):\$?[A-Za-z]{1,3}\$?(\d+)"')


def merges(path):
    """第一个工作表所有合并单元格的 (起始行, 结束行)。mergeCells 在工作表末尾，只看最后 4 MB。"""
    try:
        with zipfile.ZipFile(path) as zf:
            name = first_sheet_path(zf)
            tail = b""
            with zf.open(name) as f:
                while True:
                    chunk = f.read(1 << 20)
                    if not chunk:
                        break
                    tail = (tail + chunk)[-(4 << 20):]
            return [(int(a), int(b)) for a, b in _MERGE_RE.findall(tail)]
    except Exception:
        return []


def header_end(path, head=None, merge_list=None):
    """表头最后一行的行号：第 1 行只有一格有字、第 2 行至少 3 格 → 第 1 行是标题，表头从第 2 行开始；
    从表头第一行开始的合并单元格向下延伸到哪一行，表头就到哪一行。"""
    if head is None:
        head = []
        for r in iter_rows(path):
            head.append(r)
            if len(head) >= 2:
                break
    start = 2 if len(head) >= 2 and filled(head[0]) == 1 and filled(head[1]) >= 3 else 1
    ms = merges(path) if merge_list is None else merge_list
    return max([b for a, b in ms if a == start] + [start])


def data_rows(path):
    """数据行数（去掉标题、表头、空行）。"""
    ms = merges(path)
    head, n, he = [], 0, None
    for i, r in enumerate(iter_rows(path), 1):
        if he is None:
            head.append(r)
            if len(head) < 2:
                continue
            he = header_end(path, head, ms)
            n = sum(1 for j, h in enumerate(head, 1) if j > he and filled(h))
            continue
        if i > he and filled(r):
            n += 1
    if he is None:                                # 只有 0 或 1 行
        he = header_end(path, head, ms)
        n = sum(1 for j, h in enumerate(head, 1) if j > he and filled(h))
    return n


# =====================================================================
# 追加列 / 工作表（直接改 XML）
# =====================================================================
def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _inline(ref, value, style=None):
    s = f' s="{style}"' if style not in (None, "", "0") else ""
    if isinstance(value, bool):
        return f'<c r="{ref}"{s} t="b"><v>{int(value)}</v></c>'
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s}><v>{value!r}</v></c>'
    text = "" if value is None else str(value)
    space = ' xml:space="preserve"' if text != text.strip() else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t{space}>{escape(text)}</t></is></c>'


_ROW_OPEN = re.compile(rb"<(?:(\w+):)?row\b([^>]*?)(/?)>")
_CELL_REF = re.compile(rb'<(?:\w+:)?c\b[^>]*?\br="\$?([A-Za-z]{1,3})\$?(\d+)"')
_CELL_TAG = re.compile(rb"<(?:\w+:)?c\b([^>]*?)(/?)>")
_ATTR = lambda name: re.compile(rb"\b" + name + rb'="([^"]*)"')
_R_ATTR, _S_ATTR = _ATTR(rb"r"), _ATTR(rb"s")


def _sheet_layout(data):
    """(各行的 (行号, 开始, 结束) 列表, 最大列号, 最大行号, 工作表元素的前缀)。"""
    m = re.search(rb"<(?:(\w+):)?worksheet\b", data)
    prefix = m.group(1) if m else None
    rows, max_col, row_no = [], 0, 0
    for m in _ROW_OPEN.finditer(data):
        r = _R_ATTR.search(m.group(2))
        row_no = int(float(r.group(1))) if r else row_no + 1
        if m.group(3):                                # <row/> 空行
            rows.append((row_no, m.start(), m.end(), True))
            continue
        end = data.find(b"</" + (m.group(1) + b":" if m.group(1) else b"") + b"row>", m.end())
        if end < 0:
            raise XlsxError("工作表 XML 不完整")
        rows.append((row_no, m.start(), end, False))
    for m in _CELL_REF.finditer(data):
        max_col = max(max_col, _col_index(m.group(1).decode()))
    return rows, max_col, row_no, prefix


def append_columns(path, titles, values, data_row_numbers=None, widths=None, info_sheet=None):
    """在第一个工作表右侧追加列。
    titles：新列的表头文字；values：每个数据行写的值（与 titles 等长）。
    data_row_numbers：要写值的行号（None = 表头之后所有有内容的行）。
    widths：新列宽度；info_sheet：(名称, [(行), ...], {列字母: 宽度}) 新增工作表。
    表头为多级（合并单元格）时，新列的表头也纵向合并到表头最后一行。返回写入值的行数。
    结果写到临时文件，最后替换原文件；中途出错原文件不变。"""
    with zipfile.ZipFile(path) as zin:
        sheet = first_sheet_path(zin)
        data = zin.read(sheet)
        names = [i.filename for i in zin.infolist()]
        if info_sheet and any(n == info_sheet[0] for n, *_ in _sheets(zin)):
            raise XlsxError(f"已有工作表 {info_sheet[0]}")
        rows, max_col, max_row, prefix = _sheet_layout(data)
        ms = [(int(a), int(b)) for a, b in _MERGE_RE.findall(data)]
        ms_cols = [(m.group(1), m.group(2)) for m in re.finditer(
            rb'<(?:\w+:)?mergeCell\b[^>]*\bref="\$?([A-Za-z]{1,3})\$?\d+:\$?([A-Za-z]{1,3})\$?\d+"', data)]
        for a, b in ms_cols:                          # openpyxl 的 max_column 也算合并区域
            max_col = max(max_col, _col_index(a.decode()), _col_index(b.decode()))
        h_end = max([b for a, b in ms if a == 1] + [1])
        first_new = max_col + 1
        refs = [col_letter(first_new + k) for k in range(len(titles))]

        # 表头格式：照第 1 行最后一列的格式
        hdr_style = None
        r1 = next((r for r in rows if r[0] == 1), None)
        if r1 is None or r1[3]:
            raise XlsxError("第 1 行为空")
        for m in _CELL_TAG.finditer(data, r1[1], r1[2]):
            r = _R_ATTR.search(m.group(1))
            if r and _col_index(re.match(rb"\$?([A-Za-z]+)", r.group(1)).group(1).decode()) == max_col:
                s = _S_ATTR.search(m.group(1))
                hdr_style = s.group(1).decode() if s else None

        targets = set(data_row_numbers) if data_row_numbers is not None else None
        out, pos, written = [], 0, 0
        cell_pre = (prefix + b":") if prefix else b""
        for row_no, start, end, empty in rows:
            if row_no == 1:
                add = "".join(_inline(f"{ref}1", t, hdr_style) for ref, t in zip(refs, titles))
            elif row_no > h_end and not empty and (targets is None or row_no in targets):
                if targets is None and not _row_has_value(data, start, end):
                    continue
                add = "".join(_inline(f"{ref}{row_no}", v) for ref, v in zip(refs, values))
                written += 1
            else:
                continue
            add_b = add.encode("utf-8")
            if cell_pre:
                add_b = add_b.replace(b"<c ", b"<" + cell_pre + b"c ").replace(b"</c>", b"</" + cell_pre + b"c>") \
                    .replace(b"<v>", b"<" + cell_pre + b"v>").replace(b"</v>", b"</" + cell_pre + b"v>") \
                    .replace(b"<is>", b"<" + cell_pre + b"is>").replace(b"</is>", b"</" + cell_pre + b"is>") \
                    .replace(b"<t>", b"<" + cell_pre + b"t>").replace(b"<t ", b"<" + cell_pre + b"t ") \
                    .replace(b"</t>", b"</" + cell_pre + b"t>")
            out.append(data[pos:end])
            out.append(add_b)
            pos = end
        out.append(data[pos:])
        data = b"".join(out)
        # spans 属性只是提示，列变多以后可能不准：去掉，Excel 不需要它
        data = re.sub(rb'(<(?:\w+:)?row\b[^>]*?)\s+spans="[^"]*"', rb"\1", data)
        data = _fix_dimension(data, first_new + len(titles) - 1, max_row)
        if h_end > 1:
            data = _add_merges(data, [f"{ref}1:{ref}{h_end}" for ref in refs], prefix)
        if widths:
            data = _add_cols(data, {first_new + k: w for k, w in enumerate(widths)}, prefix)

        tmp_fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=os.path.dirname(os.path.abspath(path)))
        os.close(tmp_fd)
        try:
            extra = _info_sheet_parts(zin, info_sheet) if info_sheet else {}
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
                for info in zin.infolist():
                    if info.filename == sheet:
                        body = data
                    elif info.filename in extra:
                        body = extra.pop(info.filename)
                    else:
                        body = zin.read(info.filename)
                    zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    zi.compress_type = zipfile.ZIP_DEFLATED
                    zi.external_attr = info.external_attr
                    zout.writestr(zi, body)
                for name, body in extra.items():        # 新增的文件
                    if name not in names:
                        zout.writestr(name, body)
        except BaseException:
            os.remove(tmp)
            raise
    os.replace(tmp, path)
    return written


def _row_has_value(data, start, end):
    """这一行有没有非空的值（openpyxl 的 any(v not in (None, ""))）：有 <v> 非空，或有非空的内联文字。
    共享字符串指向空字符串的极少见，这里按有值算——调用方传入 data_row_numbers 时不走这里。"""
    seg = data[start:end]
    if re.search(rb"<(?:\w+:)?v>[^<]+</(?:\w+:)?v>", seg):
        return True
    return bool(re.search(rb"<(?:\w+:)?t(?:\s[^>]*)?>[^<]+</(?:\w+:)?t>", seg))


def _fix_dimension(data, max_col, max_row):
    ref = f"A1:{col_letter(max_col)}{max(max_row, 1)}".encode()
    return re.sub(rb'(<(?:\w+:)?dimension\b[^>]*\bref=")[^"]*(")', rb"\g<1>" + ref + rb"\2", data, count=1)


def _add_merges(data, refs, prefix):
    p = (prefix + b":") if prefix else b""
    items = b"".join(b"<" + p + b'mergeCell ref="' + r.encode() + b'"/>' for r in refs)
    m = re.search(rb"<(?:\w+:)?mergeCells\b([^>]*)>", data)
    if m:
        end = data.index(b"</" + p + b"mergeCells>", m.end())
        data = data[:end] + items + data[end:]
        cnt = re.search(rb'\bcount="(\d+)"', m.group(1))
        if cnt:
            n = int(cnt.group(1)) + len(refs)
            head = m.group(0).replace(cnt.group(0), b'count="' + str(n).encode() + b'"')
            data = data[:m.start()] + head + data[m.end():]
        return data
    raise XlsxError("没有 mergeCells")


def _add_cols(data, widths, prefix):
    """给新列设宽度。已有的 <col> 覆盖到新列时先把它拆开（Excel 不允许范围重叠）。"""
    p = (prefix + b":") if prefix else b""
    m = re.search(rb"<(?:\w+:)?cols>(.*?)</(?:\w+:)?cols>", data, re.S)
    cols = []
    if m:
        if len(re.findall(rb"<(?:\w+:)?col\b", m.group(1))) != len(re.findall(rb"<(?:\w+:)?col\b[^>]*?/>", m.group(1))):
            raise XlsxError("不认识的列宽格式")
        for c in re.finditer(rb"<(?:\w+:)?col\b([^>]*?)/>", m.group(1)):
            attrs = c.group(1)
            lo = int(re.search(rb'\bmin="(\d+)"', attrs).group(1))
            hi = int(re.search(rb'\bmax="(\d+)"', attrs).group(1))
            rest = re.sub(rb'\s*\b(min|max)="\d+"', b"", attrs)
            cols.append([lo, hi, rest])
    new = sorted(widths)
    pieces = []
    for lo, hi, rest in cols:
        cur = lo
        for c in [x for x in new if lo <= x <= hi]:
            if cur <= c - 1:
                pieces.append((cur, c - 1, rest))
            cur = c + 1
        if cur <= hi:
            pieces.append((cur, hi, rest))
    for c in new:
        pieces.append((c, c, f' width="{widths[c]}" customWidth="1"'.encode()))
    pieces.sort()
    body = b"".join(b"<" + p + b'col min="' + str(a).encode() + b'" max="' + str(b).encode() + b'"' + r + b"/>"
                    for a, b, r in pieces)
    block = b"<" + p + b"cols>" + body + b"</" + p + b"cols>"
    if m:
        return data[:m.start()] + block + data[m.end():]
    s = re.search(rb"<(?:\w+:)?sheetData\b", data)
    return data[:s.start()] + block + data[s.start():]


def _info_sheet_parts(zin, info_sheet):
    """新增一个工作表需要改的文件：工作表本身、workbook.xml、关系、[Content_Types].xml。"""
    title, rows, widths = info_sheet
    wb = zin.read("xl/workbook.xml").decode("utf-8")
    rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    ct = zin.read("[Content_Types].xml").decode("utf-8")
    used = set(zin.NameToInfo)
    n = 1
    while f"xl/worksheets/sheet{n}.xml" in used:
        n += 1
    part = f"xl/worksheets/sheet{n}.xml"
    ids = [int(x) for x in re.findall(r'\bsheetId="(\d+)"', wb)] or [0]
    rids = re.findall(r'\bId="([^"]+)"', rels)
    k = 1
    while f"rIdYz{k}" in rids:
        k += 1
    rid = f"rIdYz{k}"
    m = re.search(r"<(?:(\w+):)?sheets\b[^>]*>", wb)
    pre = (m.group(1) + ":") if m and m.group(1) else ""
    r_prefix = re.search(r'xmlns:(\w+)="' + re.escape(REL_NS) + '"', wb)
    if r_prefix:
        rp = r_prefix.group(1)
        wb_new = wb
    else:
        rp = "r"
        wb_new = re.sub(r"(<(?:\w+:)?workbook\b)", r'\1 xmlns:r="' + REL_NS + '"', wb, count=1)
    entry = f'<{pre}sheet name="{escape(title, {chr(34): "&quot;"})}" sheetId="{max(ids) + 1}" {rp}:id="{rid}"/>'
    wb_new = wb_new.replace(f"</{pre}sheets>", entry + f"</{pre}sheets>", 1)
    rels_new = rels.replace("</Relationships>",
                            f'<Relationship Id="{rid}" Type="{WORKSHEET_REL}" '
                            f'Target="worksheets/sheet{n}.xml"/></Relationships>', 1)
    ct_new = ct.replace("</Types>", f'<Override PartName="/{part}" ContentType="{SHEET_CT}"/></Types>', 1)
    col_xml = "".join(f'<col min="{_col_index(c)}" max="{_col_index(c)}" width="{w}" customWidth="1"/>'
                      for c, w in sorted(widths.items(), key=lambda x: _col_index(x[0])))
    body = []
    for i, row in enumerate(rows, 1):
        body.append(f'<row r="{i}">' + "".join(_inline(f"{col_letter(j)}{i}", v) for j, v in enumerate(row, 1))
                    + "</row>")
    sheet_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 f'<worksheet xmlns="{MAIN_NS}" xmlns:r="{REL_NS}">'
                 + (f"<cols>{col_xml}</cols>" if col_xml else "")
                 + "<sheetData>" + "".join(body) + "</sheetData></worksheet>")
    return {"xl/workbook.xml": wb_new.encode("utf-8"), "xl/_rels/workbook.xml.rels": rels_new.encode("utf-8"),
            "[Content_Types].xml": ct_new.encode("utf-8"), part: sheet_xml.encode("utf-8")}
