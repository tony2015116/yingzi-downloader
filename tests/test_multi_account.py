# -*- coding: utf-8 -*-
"""不同场用不同账号：场列表按账号分组、任务按账号分批、分批运行（换账号 / 某账号登录失败只影响它那一批）。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import app_gui  # noqa: E402
import yz_core as core  # noqa: E402


def test_parse_and_format_groups():
    text = "岭南场\n宾阳一场；横县场\n\n【示例账号B】\n金沙一场\n金沙二场\n\n[示例账号C]\n古平场\n金沙一场\n"
    names, acct = app_gui.parse_farm_groups(text)
    assert names == ["岭南场", "宾阳一场", "横县场", "金沙一场", "金沙二场", "古平场"]
    assert acct == {"金沙一场": "示例账号B", "金沙二场": "示例账号B", "古平场": "示例账号C"}
    out = app_gui.format_farm_groups(names, acct)
    assert out == "岭南场\n宾阳一场\n横县场\n\n【示例账号B】\n金沙一场\n金沙二场\n\n【示例账号C】\n古平场"
    assert app_gui.parse_farm_groups(out) == (names, acct)
    assert app_gui.parse_farm_groups("全部场\n古平场", skip=("全部场",))[0] == ["古平场"]


def test_group_accounts_keeps_first_seen_order():
    ts = [{"account": "B", "i": 1}, {"i": 2}, {"account": "B", "i": 3}, {"account": "A", "i": 4}]
    g = app_gui.group_accounts(ts, current="A")
    assert [(a, [t["i"] for t in x]) for a, x in g] == [("B", [1, 3]), ("A", [2, 4])]


def test_run_accounts_batches(monkeypatch):
    calls, seen = [], []

    def fake_run_all(segments, user, pwd, fn):
        calls.append((user, pwd, [len(t) for _, t in segments]))
        if user == "坏账号":
            fn(1, 0, "fail", "密码错")
            raise core.LoginFatal("账号或密码错误")
        for i in range(1, sum(len(t) for _, t in segments) + 1):
            fn(i, 0, "ok", None)
        return ["r"] * sum(len(t) for _, t in segments)
    monkeypatch.setattr(core, "run_all", fake_run_all)
    monkeypatch.setattr(core, "_stopped", lambda: False)
    batches = [("A", "pa", [("ad1", [1, 2])]), ("坏账号", "x", [("ad1", [3, 4])]),
               ("没密码", "", [("ad2", [5])]), ("B", "pb", [("ad2", [6])])]
    res = core.run_accounts(batches, lambda i, n, st, info=None: seen.append((i, st)))
    assert res == ["r", "r", "r"]
    assert [c[0] for c in calls] == ["A", "坏账号", "B"]           # 没密码的账号不启动浏览器
    assert seen == [(1, "ok"), (2, "ok"), (3, "fail"), (4, "fail"), (5, "fail"), (6, "ok")]


def test_run_accounts_single_login_fatal_still_raises(monkeypatch):
    def boom(segments, user, pwd, fn):
        raise core.LoginFatal("账号或密码错误")
    monkeypatch.setattr(core, "run_all", boom)
    monkeypatch.setattr(core, "_stopped", lambda: False)
    try:
        core.run_accounts([("A", "p", [("ad", [1])])])
        raise AssertionError
    except core.LoginFatal:
        pass
