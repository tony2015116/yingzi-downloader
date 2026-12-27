# -*- coding: utf-8 -*-
"""数据处理合并进下载器：下载后整理成 .rds 的分组、命名，以及猪只转移 / 母猪档案的整理结果。"""

import os
import sys

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import app_fpf  # noqa: E402


def _xlsx(path, rows):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb = openpyxl.Workbook()
    for r in rows:
        wb.active.append(r)
    wb.save(path)
    return path


def test_plan_sow_groups_by_date_field(tmp_path):
    d = tmp_path / "母猪综合查询"
    a = _xlsx(str(d / "配种" / "a.xlsx"), [["x"]])
    b = _xlsx(str(d / "配种" / "b.xlsx"), [["x"]])
    c = _xlsx(str(d / "断奶" / "c.xlsx"), [["x"]])
    g = lambda f, s, e: {"filters": {f: f"{s} ~ {e}"}}          # noqa: E731
    jobs = app_fpf.plan_after("report", [(g("配种日期", "2026-02-01", "2026-02-28"), b),
                                         (g("配种日期", "2026-01-01", "2026-01-31"), a),
                                         (g("断奶日期", "2026-01-01", "2026-01-31"), c),
                                         (g("配种日期", "2026-03-01", "2026-03-31"), str(d / "没有.xlsx"))])
    by = {os.path.basename(out): (paths, opt) for _, paths, out, opt in jobs}
    assert set(by) == {"母猪综合查询_配种_2026-01-01~2026-02-28", "母猪综合查询_断奶_2026-01-01~2026-01-31"}
    paths, opt = by["母猪综合查询_配种_2026-01-01~2026-02-28"]
    assert sorted(paths) == sorted([a, b]) and opt == {"data_type": "配种"}
    assert all(os.path.dirname(out) == str(d / "配种") for _, _, out, _ in jobs if "配种" in out)


def test_plan_unknown_kind_or_nothing():
    assert app_fpf.plan_after("genetic", [({}, "x")]) == []
    assert app_fpf.plan_after("transfer", [({}, "/没有这个文件夹")]) == []


@pytest.fixture
def no_user_cfg(monkeypatch, tmp_path):
    from fpf import schema
    monkeypatch.setattr(app_fpf, "CONFIG_PATH", str(tmp_path / "cfg.json"))
    monkeypatch.setattr(schema, "ALIAS_PATH", str(tmp_path / "alias.json"))
    monkeypatch.setattr(schema, "BASELINE_PATH", str(tmp_path / "baseline.json"))


def test_after_download_transfer_and_archive(tmp_path, no_user_cfg):
    t = tmp_path / "猪只转移" / "金沙一场_202601"
    _xlsx(str(t / "ZY20260105001_调拨_汽运_金沙一场-郭祥一场_后备母猪_2头_20260105.xlsx"),
          [["耳号", "品种品系"], ["A1", "S332"], ["A2", "托美"]])
    _xlsx(str(t / "猪只转移汇总表.xlsx"), [["汇总"], [1]])          # 文件名不符合规则：不读
    lines = []
    out = app_fpf.after_download("transfer", [({"name": "金沙一场_202601"}, str(t))], lines.append)
    assert len(out) == 1 and out[0].endswith(".rds") and os.path.getsize(out[0]) > 50
    assert not os.path.exists(out[0][:-4] + "_完整合并.rds")          # 猪只转移的结果本来就有全部列
    assert os.path.dirname(out[0]) == str(t)
    assert any("跳过 1 个文件名不符合规则" in ln for ln in lines)

    a = _xlsx(str(tmp_path / "母猪档案" / "母猪档案_大庆一场_后备生产阶段_2条_20261101_0805.xlsx"),
              [["耳号", "品种品系"], ["B1", "SYX32"], ["B2", "S332"]])
    out = app_fpf.after_download("sowfile", [({}, a)], lines.append)
    assert len(out) == 1 and os.path.basename(out[0]).startswith("母猪档案_")


def test_after_download_failure_does_not_raise(tmp_path, no_user_cfg):
    bad = _xlsx(str(tmp_path / "母猪档案" / "母猪档案_大庆一场_后备生产阶段_2条_20261101_0805.xlsx"),
                [["耳号"], ["B1"]])                               # 缺「品种品系」列
    lines = []
    assert app_fpf.after_download("sowfile", [({}, bad)], lines.append) == []
    assert any("整理失败" in ln for ln in lines)


def test_command_line_detection():
    assert app_fpf.is_command_line(["--cli", "a.xlsx", "-o", "b.rds"])
    assert app_fpf.is_command_line(["--judge", "S332"])
    assert not app_fpf.is_command_line(["--run-schedule"])
