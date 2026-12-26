# -*- coding: utf-8 -*-
"""性能记录：记下用时，但不改变函数的返回值和异常。"""

import csv
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_core as core  # noqa: E402


def test_timed(tmp_path, monkeypatch):
    monkeypatch.setattr(core, "_app_dir", lambda: str(tmp_path))
    core.PERF["feature"] = "测试功能"

    @core.timed("加法")
    def add(a, b):
        return a + b

    @core.timed("出错的步骤")
    def bad():
        raise ValueError("x")

    @core.timed("停止")
    def stop():
        raise core.StopRequested()

    assert add(1, 2) == 3
    with pytest.raises(ValueError):
        bad()
    with pytest.raises(core.StopRequested):
        stop()
    with open(tmp_path / core.PERF_FILE, encoding="utf-8-sig") as f:
        rows = list(csv.reader(f))
    assert rows[0] == ["时间", "功能", "步骤", "秒", "结果"]
    assert [(r[1], r[2], r[4]) for r in rows[1:]] == [("测试功能", "加法", "完成"), ("测试功能", "出错的步骤", "出错 ValueError"),
                                                      ("测试功能", "停止", "停止")]


def test_api_records(tmp_path, monkeypatch):
    monkeypatch.setattr(core, "_app_dir", lambda: str(tmp_path))
    core.PERF["feature"] = "猪只转移"
    core.save_api_records([{"m": "POST", "u": "https://x/api?farm", "req": {"farm": "s"}}, "不是记录"])
    text = (tmp_path / core.API_FILE).read_text(encoding="utf-8").strip().splitlines()
    assert len(text) == 1 and '"feature": "猪只转移"' in text[0]


def test_perf_off(tmp_path, monkeypatch):
    monkeypatch.setattr(core, "_app_dir", lambda: str(tmp_path))
    monkeypatch.setitem(core.PERF, "on", False)
    core.perf("x", 1)
    assert not (tmp_path / core.PERF_FILE).exists()
