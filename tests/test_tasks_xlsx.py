# -*- coding: utf-8 -*-
"""各功能里换成 yz_xlsx 的地方：同一个函数，分别用 yz_xlsx 和 openpyxl 读取，输出必须完全相同。"""

import datetime
import os
import shutil
import sys

import openpyxl
import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, HERE)

import yz_core as core  # noqa: E402
import yz_xlsx  # noqa: E402
import task_genetic as gn  # noqa: E402
import task_pedigree as pd  # noqa: E402
import task_sowfile as sw  # noqa: E402
import task_transfer as tr  # noqa: E402
from test_xlsx import real_export, full_values  # noqa: E402

core.LOG_HOOK = lambda line: None


@pytest.fixture
def with_openpyxl(monkeypatch):
    """把 yz_xlsx 的读取换成 openpyxl（原来的读法）。"""
    def use():
        monkeypatch.setattr(yz_xlsx, "iter_rows", yz_xlsx._openpyxl_rows)
        monkeypatch.setattr(yz_xlsx, "read_rows", lambda p: list(yz_xlsx._openpyxl_rows(p)))
    return use


def code_export(path, codes, farm, seed=0, title=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "系谱信息"
    r = 1
    if title:
        ws.cell(1, 1, "系谱查询结果")
        r = 2
    for c, h in enumerate(["序号", "国标编码", "父亲国标", "母亲国标", "出生日期", "场"], 1):
        ws.cell(r, c, h)
    for i, code in enumerate(codes, 1):
        ws.cell(r + i, 1, i)
        ws.cell(r + i, 2, code)
        ws.cell(r + i, 3, f"F{code}")
        ws.cell(r + i, 4, None if i % 5 == 0 else f"M{code}")
        ws.cell(r + i, 5, datetime.datetime(2025, 1, 1) + datetime.timedelta(days=i)).number_format = "yyyy-mm-dd"
        ws.cell(r + i, 6, farm)
    wb.save(path)


def test_genetic_merge(tmp_path, with_openpyxl):
    parts = []
    for k in range(3):
        p = str(tmp_path / f"p{k}.xlsx")
        real_export(p, n=300 + k * 50, title=True, multi=True, seed=k)
        parts.append(p)
    a, b = str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")
    n_fast = gn.merge_xlsx(parts, a)
    with_openpyxl()
    n_old = gn.merge_xlsx(parts, b)
    assert n_fast == n_old
    assert full_values(a) == full_values(b)


def test_pedigree_merge_and_codes(tmp_path, with_openpyxl):
    pieces = []
    for k, farm in enumerate(["龙马一场", "信宜场"]):
        p = str(tmp_path / f"s{k}.xlsx")
        code_export(p, [f"CN{k}{i:04d}" for i in range(120)], farm, title=bool(k))
        pieces.append({"path": p, "farm": farm, "status": "在场"})
    fast_codes = [pd.found_codes(x["path"]) for x in pieces]
    a, b = str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")
    n_fast = pd.merge_with_source(pieces, a)
    with_openpyxl()
    old_codes = [pd.found_codes(x["path"]) for x in pieces]
    n_old = pd.merge_with_source(pieces, b)
    assert fast_codes == old_codes and len(fast_codes[0]) == 120
    assert n_fast == n_old
    assert full_values(a) == full_values(b)


def test_codes_from_file(tmp_path, with_openpyxl):
    p = str(tmp_path / "codes.xlsx")
    code_export(p, [f"CN{i:05d}" for i in range(80)], "龙马一场")
    fast = gn.codes_from_file(p)
    with_openpyxl()
    assert fast == gn.codes_from_file(p)


@pytest.mark.parametrize("title,multi", [(True, True), (False, False), (False, True)])
def test_core_data_rows(tmp_path, title, multi):
    p = str(tmp_path / "e.xlsx")
    real_export(p, n=400, title=title, multi=multi)
    assert core.xlsx_data_rows(p) == core._xlsx_data_rows_openpyxl(p)


@pytest.mark.parametrize("multi", [False, True])
def test_sowfile_annotate(tmp_path, monkeypatch, multi):
    src = str(tmp_path / "src.xlsx")
    real_export(src, n=600, title=False, multi=multi)
    a, b = str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")
    shutil.copy(src, a)
    shutil.copy(src, b)

    class Frozen(datetime.datetime):
        @classmethod
        def now(cls, tz=None):
            return datetime.datetime(2026, 12, 26, 10, 0, 0)
    monkeypatch.setattr(sw.datetime, "datetime", Frozen)
    st = sw.resolve_stage("1")
    rows_fast = sw.annotate_xlsx(a, "龙马一场", st, 590)

    def broken(*args):
        raise yz_xlsx.XlsxError("测试：改用 openpyxl")
    monkeypatch.setattr(sw, "_annotate_fast", broken)
    rows_old = sw.annotate_xlsx(b, "龙马一场", st, 590)
    assert rows_fast == rows_old
    assert full_values(a) == full_values(b)


def test_transfer_read_table(tmp_path, with_openpyxl):
    p = str(tmp_path / "t.xlsx")
    code_export(p, [f"CN{i:03d}" for i in range(30)], "信宜场")
    fast = tr._read_table(p)
    # 原来的读法：openpyxl 只读模式，按文件自报的范围（这个文件的范围是正确的）
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    old_rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    wb.close()
    for i, r in enumerate(old_rows):
        if sum(1 for c in r if str(c or "").strip()) >= 3:
            head = [str(c or "").strip() or f"列{j + 1}" for j, c in enumerate(r)]
            data = [r2 for r2 in old_rows[i + 1:] if any(str(c or "").strip() for c in r2)]
            break
    assert fast == (head, data)
