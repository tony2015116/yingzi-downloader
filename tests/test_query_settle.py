# -*- coding: utf-8 -*-
"""查询结果确认：上一批和这一批都是 0 条时，查询请求一返回就认，不再等满 15 秒。"""
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import task_genetic as gn  # noqa: E402


def _patch(monkeypatch, net):
    monkeypatch.setattr(gn, "net_state", lambda d: net)
    monkeypatch.setattr(gn.core, "spinning", lambda d: False)
    monkeypatch.setattr(gn, "query_total", lambda d: 0)
    monkeypatch.setattr(gn, "_qstate", lambda d: {"sig": "empty"})
    monkeypatch.setattr(gn, "check_stop", lambda: None)


def test_zero_after_zero_returns_fast_when_request_done(monkeypatch):
    _patch(monkeypatch, {"p": 0, "s": 1, "d": 1})
    t = time.time()
    assert gn._settled_total(None, 0, "empty", t) == 0
    assert time.time() - t < 3


def test_without_network_info_still_waits_for_stale(monkeypatch):
    _patch(monkeypatch, None)
    t0 = time.time() - 14.0                       # 已经点了 14 秒
    t = time.time()
    assert gn._settled_total(None, 0, "empty", t0) == 0
    assert time.time() - t >= 0.9                 # 没有网络信息：仍按旧办法等到 15 秒
