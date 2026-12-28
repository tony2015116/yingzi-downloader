# -*- coding: utf-8 -*-
"""「保存到」：按月 / 按季度 / 按年 文件夹；整季度一次导出（超 5 万条退回逐月）；换了文件夹也认得以前下载的。"""
import datetime as dt
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_core as core  # noqa: E402
import schedule_plan as sp  # noqa: E402
import task_report as rp  # noqa: E402
import task_transfer as tr  # noqa: E402

core.LOG_HOOK = lambda line: None
D = dt.date


@pytest.fixture
def root(tmp_path, monkeypatch):
    monkeypatch.setitem(rp.CONFIG, "DOWNLOAD_DIR", str(tmp_path / "母猪综合查询"))
    monkeypatch.setitem(rp.CONFIG, "FLAT", False)
    monkeypatch.setitem(rp.CONFIG, "DATE_FOLDERS", True)
    monkeypatch.setitem(rp.CONFIG, "REFRESH_RECENT_MONTHS", 1)
    monkeypatch.setattr(rp, "log", lambda m: None)
    return tmp_path / "母猪综合查询"


def put(root, rel, a, b, n=10, org="公司"):
    """在 配种/<rel> 下放一个已下载的文件。"""
    d = root / "配种" / rel
    d.mkdir(parents=True, exist_ok=True)
    p = d / f"母猪综合查询_{org}_配种日期_{a}~{b}_{n}条.xlsx"
    p.write_bytes(b"x")
    return str(p)


# ---------------------------------------------------------------- 规则
def test_auto_layout():
    assert sp.auto_layout(D(2025, 1, 1), D(2025, 12, 31)) == "year"          # 去年 / 全年
    assert sp.auto_layout(D(2026, 1, 1), D(2026, 12, 27)) == "year"          # 本年至今
    assert sp.auto_layout(D(2026, 4, 1), D(2026, 6, 30)) == "quarter"
    assert sp.auto_layout(D(2026, 1, 1), D(2026, 3, 31)) == "quarter"        # 一季度不算全年
    assert sp.auto_layout(D(2026, 6, 1), D(2026, 6, 30)) == "month"
    assert sp.auto_layout(D(2026, 12, 20), D(2026, 12, 27)) == "month"
    assert sp.resolve_layout("year", D(2026, 6, 1), D(2026, 6, 30)) == "year"


def test_period_folder_layouts(monkeypatch):
    monkeypatch.setitem(core.CONFIG, "FLAT", False)
    monkeypatch.setitem(core.CONFIG, "DATE_FOLDERS", True)
    j = os.path.join
    assert core.period_folder("b", "2026-05-01", "2026-05-31") == j("b", "2026年", "05月")
    assert core.period_folder("b", "2026-05-01", "2026-05-31", "quarter") == j("b", "2026年", "第2季度")
    assert core.period_folder("b", "2026-05-01", "2026-05-31", "year") == j("b", "2026年")
    assert core.period_folder("b", "2026-04-01", "2026-06-30", "quarter") == j("b", "2026年", "第2季度")
    assert core.period_folder("b", "2026-01-01", "2026-06-30", "quarter") == j("b", "2026年")


def test_report_folder(root):
    j = os.path.join
    g = lambda a, b, lay: rp.make_group("配种日期", a, b, "公司", lay)       # noqa: E731
    assert rp.report_folder(g("2026-05-01", "2026-05-31", "month")) == j(str(root), "配种", "2026年", "05月")
    assert rp.report_folder(g("2026-05-01", "2026-05-31", "quarter")) == j(str(root), "配种", "2026年", "第2季度")
    assert rp.report_folder(g("2026-05-01", "2026-05-31", "year")) == j(str(root), "配种", "2026年")
    assert rp.report_folder(g("2026-04-01", "2026-06-30", "quarter")) == j(str(root), "配种", "2026年", "第2季度")
    assert rp.report_folder(g("2026-04-01", "2026-06-30", "month")) == j(str(root), "配种", "2026年")
    assert rp.report_folder(g("2026-12-01", "2026-12-27", "year")) == j(str(root), "配种")   # 不足一个月


# ---------------------------------------------------------------- 规划
def test_plan_whole_quarters(root):
    q = rp.plan_pieces("配种日期", "公司", D(2025, 1, 1), D(2025, 12, 31), whole_quarter=True)
    assert q == [(D(2025, 1, 1), D(2025, 3, 31)), (D(2025, 4, 1), D(2025, 6, 30)),
                 (D(2025, 7, 1), D(2025, 9, 30)), (D(2025, 10, 1), D(2025, 12, 31))]
    assert len(rp.plan_pieces("配种日期", "公司", D(2025, 1, 1), D(2025, 12, 31))) == 12      # 不勾：逐月
    # 本年至今：没过完的季度仍逐月，当月不足一个月单独一段
    p = rp.plan_pieces("配种日期", "公司", D(2026, 1, 1), D(2026, 11, 15), whole_quarter=True)
    assert p[:3] == [(D(2026, 1, 1), D(2026, 3, 31)), (D(2026, 4, 1), D(2026, 6, 30)), (D(2026, 7, 1), D(2026, 9, 30))]
    assert p[3:] == [(D(2026, 10, 1), D(2026, 10, 31)), (D(2026, 11, 1), D(2026, 11, 15))]


def test_plan_respects_earlier_downloads(root):
    put(root, "2025年/02月", "2025-02-01", "2025-02-28")          # 一季度以前逐月下过 → 仍逐月（跳过的月照样跳过）
    put(root, "2025年", "2025-10-01", "2025-12-31")               # 四季度以前整季度导出过
    p = rp.plan_pieces("配种日期", "公司", D(2025, 1, 1), D(2025, 12, 31), whole_quarter=True)
    assert p[:3] == [(D(2025, 1, 1), D(2025, 1, 31)), (D(2025, 2, 1), D(2025, 2, 28)), (D(2025, 3, 1), D(2025, 3, 31))]
    assert p[-1] == (D(2025, 10, 1), D(2025, 12, 31))
    # 只下「上月」（12 月），但它在整季度文件里：改成整季度重下，不单独下一个月（免得重叠）
    assert rp.plan_pieces("配种日期", "公司", D(2025, 12, 1), D(2025, 12, 31)) == [(D(2025, 10, 1), D(2025, 12, 31))]


# ---------------------------------------------------------------- 已下载 / 跳过
def test_existing_download_any_layout(root):
    p = put(root, "2025年/05月", "2025-05-01", "2025-05-31", 123)
    g = rp.make_group("配种日期", "2025-05-01", "2025-05-31", "公司", "year")    # 现在选了按年
    assert rp.existing_download(g) == (p, 123)
    q = put(root, "2025年/第3季度", "2025-07-01", "2025-09-30", 900)
    assert rp.existing_download(rp.make_group("配种日期", "2025-08-01", "2025-08-31", "公司", "month")) == (q, 900)
    assert rp.existing_download(rp.make_group("配种日期", "2025-07-01", "2025-09-30", "公司", "year")) == (q, 900)
    assert rp.existing_download(rp.make_group("配种日期", "2025-06-01", "2025-06-30", "公司")) is None


def test_skip_quarter_with_recent_month(root):
    put(root, "2026年", "2026-07-01", "2026-09-30")
    g = rp.make_group("配种日期", "2026-07-01", "2026-09-30", "公司", "year")
    assert rp.skip_info(g, today=D(2026, 12, 27)) is not None
    assert rp.skip_info(g, today=D(2026, 10, 5)) is None                      # 9 月是最近一个月：整季度重下


# ---------------------------------------------------------------- 下载后清理 / 退回逐月
class FakeSplit:
    def __init__(self, tmp_path, quarter_rows=None):
        self.tmp, self.quarter_rows, self.calls = tmp_path, quarter_rows, []

    def __call__(self, driver, group):
        self.calls.append(group["name"])
        _, a, b = rp._date_filter(group)
        if rp._is_full_quarter(a, b) and self.quarter_rows is None:
            raise rp.NeedSplit(72000)
        f = self.tmp / f"dl{len(self.calls)}.xlsx"
        f.write_bytes(b"y")
        return str(f), 100, 100


def test_quarter_download_replaces_month_files(root, tmp_path, monkeypatch):
    old = [put(root, "2025年/04月", "2025-04-01", "2025-04-30"), put(root, "2025年/第2季度", "2025-05-01", "2025-05-31")]
    monkeypatch.setattr(rp, "iteration", FakeSplit(tmp_path, quarter_rows=30000))
    monkeypatch.setattr(rp, "_write_record", lambda *a: None)
    g = rp.make_group("配种日期", "2025-04-01", "2025-06-30", "公司", "quarter")
    r = rp.download_group(None, g)
    assert os.path.dirname(r["path"]).endswith(os.path.join("2025年", "第2季度")) and r["parts"] == 1
    assert not any(os.path.exists(p) for p in old)                             # 被整季度文件取代
    assert [x[:2] for x in rp.period_files("配种日期", "公司")] == [(D(2025, 4, 1), D(2025, 6, 30))]


def test_quarter_over_limit_falls_back_to_months(root, tmp_path, monkeypatch):
    oldq = put(root, "2025年", "2025-10-01", "2025-12-31")                    # 以前整季度导出过，现在超了
    fake = FakeSplit(tmp_path)
    monkeypatch.setattr(rp, "iteration", fake)
    monkeypatch.setattr(rp, "_write_record", lambda *a: None)
    g = rp.make_group("配种日期", "2025-10-01", "2025-12-31", "公司", "year")
    r = rp.download_group(None, g)
    assert len(fake.calls) == 4 and r["parts"] == 3 and r["total"] == 300
    got = sorted((x, y) for x, y, _ in rp.period_files("配种日期", "公司"))
    assert got == [(D(2025, 10, 1), D(2025, 10, 31)), (D(2025, 11, 1), D(2025, 11, 30)), (D(2025, 12, 1), D(2025, 12, 31))]
    assert not os.path.exists(oldq)
    assert all(os.path.dirname(p).endswith("2025年") for *_, p in rp.period_files("配种日期", "公司"))   # 按年：都在年份文件夹


def test_month_redownload_moves_to_new_layout(root, tmp_path, monkeypatch):
    old = put(root, "2025年/03月", "2025-03-01", "2025-03-31")
    monkeypatch.setattr(rp, "iteration", FakeSplit(tmp_path))
    monkeypatch.setattr(rp, "_write_record", lambda *a: None)
    r = rp.download_group(None, rp.make_group("配种日期", "2025-03-01", "2025-03-31", "公司", "year"))
    assert os.path.dirname(r["path"]).endswith("2025年") and not os.path.exists(old)   # 不留两份


# ---------------------------------------------------------------- 猪只转移
def test_transfer_layout_and_skip(tmp_path, monkeypatch):
    monkeypatch.setitem(tr.CONFIG, "DOWNLOAD_DIR", str(tmp_path / "猪只转移"))
    monkeypatch.setitem(tr.CONFIG, "REFRESH_RECENT_MONTHS", 1)
    monkeypatch.setitem(tr.CONFIG, "MANUAL_PARAMS", False)
    monkeypatch.setitem(core.CONFIG, "FLAT", False)
    monkeypatch.setitem(core.CONFIG, "DATE_FOLDERS", True)
    g = tr.make_group("金沙一场", "2025-05-01 00:00:00", "2025-05-31 23:59:59", "quarter")
    f = tr.task_folder(g)
    assert os.path.join("2025年", "第2季度") in f
    old = tr.task_folder(g, "month")                                          # 以前按月下完的
    os.makedirs(old)
    with open(os.path.join(old, tr.DONE_MARK), "w", encoding="utf-8") as fh:
        fh.write('{"rows": 7}')
    assert tr.skip_info(g, today=D(2026, 12, 27)) == (old, 7)


def test_schedule_expand_layout():
    out = sp.expand([{"kind": "report", "org": "公司", "field": "配种日期", "layout": "auto"},
                     {"kind": "transfer", "farm": "甲场", "split": True}], "今年（截至昨天）", today=D(2026, 12, 28))
    rep = [p for k, p in out if k == "report"]
    assert len(rep) == 1 and rep[0]["layout"] == "year" and rep[0]["whole_quarter"] is True
    assert rep[0]["start"] == "2026-01-01" and rep[0]["end"] == "2026-12-27"
    assert {p["layout"] for k, p in out if k == "transfer"} == {"year"}
