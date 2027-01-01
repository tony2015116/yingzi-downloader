# -*- coding: utf-8 -*-
"""时区设置：现在时间按设定时区；定时下载换算成电脑时间。"""
import datetime
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_clock as clock  # noqa: E402
import schedule_plan as sp  # noqa: E402


def teardown_function(_):
    clock.set_offset(None)


def test_now_follows_offset():
    utc = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None)
    clock.set_offset(480)
    assert abs((clock.now() - utc).total_seconds() - 8 * 3600) < 5
    clock.set_offset(-300)
    assert abs((clock.now() - utc).total_seconds() + 5 * 3600) < 5
    clock.set_offset(None)
    assert abs((clock.now() - datetime.datetime.now()).total_seconds()) < 5
    clock.set_offset("bad")
    assert clock.offset() is None
    assert clock.label(480) == "UTC+8" and clock.label(330) == "UTC+5:30" and clock.label(-180) == "UTC-3"


def test_schtasks_converted_when_tz_differs(monkeypatch):
    monkeypatch.setattr(clock, "pc_offset_minutes", lambda at=None: 0)      # 电脑在 UTC+0
    sched = {"mode": "windows", "freq": "weekly", "weekday": 0, "time": "07:30", "templates": [{"kind": "sow"}]}
    clock.set_offset(None)
    args = sp.schtasks_create_args(sched, "x")
    assert args[args.index("/SC") + 1] == "WEEKLY" and args[args.index("/ST") + 1] == "07:30"
    clock.set_offset(480)                                                   # 北京时间 07:30 = UTC 前一天 23:30
    args = sp.schtasks_create_args(sched, "x")
    assert args[args.index("/SC") + 1] == "DAILY" and args[args.index("/ST") + 1] == "23:30"
    assert "/D" not in args
    assert clock.to_pc_time(datetime.time(7, 30)) == (datetime.time(23, 30), -1)


def test_due_today_uses_tz(monkeypatch):
    clock.set_offset(480)
    today = clock.today()
    sched = {"mode": "windows", "freq": "weekly", "weekday": today.weekday(), "time": "07:30",
             "templates": [{"kind": "sow"}]}
    assert sp.due_today(sched)
    sched["weekday"] = (today.weekday() + 1) % 7
    assert not sp.due_today(sched)
    assert "（UTC+8）" in sp.describe(sched)
