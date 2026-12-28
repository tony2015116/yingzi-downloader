"""记住登录：首页偶尔卡住不出菜单时，先刷新一次，不要直接重新登录。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_core as core  # noqa: E402

core.LOG_HOOK = lambda line: None


class FakeDriver:
    current_url = "https://portal.yingzi.com/#/frontPage"

    def __init__(self):
        self.refreshed = 0

    def refresh(self):
        self.refreshed += 1


def setup(monkeypatch, at_home):
    d = FakeDriver()
    logs = []
    monkeypatch.setattr(core, "log", lambda m: logs.append(m))
    monkeypatch.setitem(core.CONFIG, "KEEP_LOGIN", True)
    monkeypatch.setitem(core.CONFIG, "KEEP_LOGIN_WAIT", 0.3)
    monkeypatch.setitem(core.CONFIG, "KEEP_LOGIN_RETRY_WAIT", 0.3)
    monkeypatch.setitem(core.CONFIG, "POLL", 0.05)
    monkeypatch.setattr(core, "_load_home_url", lambda: d.current_url)
    monkeypatch.setattr(core, "open_url", lambda drv, u: None)
    monkeypatch.setattr(core, "_at_home", lambda drv: at_home(drv))
    monkeypatch.setattr(core, "_login_form_visible", lambda drv: False)
    monkeypatch.setattr(core, "dismiss_guide", lambda drv: None)
    monkeypatch.setattr(core, "perf", lambda *a, **k: None)
    return d, logs


def test_refresh_once_then_home(monkeypatch):
    d, logs = setup(monkeypatch, lambda drv: drv.refreshed > 0)
    core.login.__wrapped__(d, "u", "p")
    assert d.refreshed == 1 and any("刷新后已进入系统" in m for m in logs)


def test_still_stuck_falls_back_to_login(monkeypatch):
    d, logs = setup(monkeypatch, lambda drv: False)
    saved = []
    monkeypatch.setattr(core, "save_debug", lambda drv, tag: saved.append(tag))
    monkeypatch.setattr(core, "_js", lambda *a, **k: {})
    monkeypatch.setattr(core, "_cdp_cookies", lambda drv: [])

    calls = []

    def open_url(drv, u):                     # 第二次打开 = 已经去重新登录了，测到这里为止
        calls.append(u)
        if len(calls) > 1:
            raise core.LoginFatal("stop")
    monkeypatch.setattr(core, "open_url", open_url)
    try:
        core.login.__wrapped__(d, "u", "p")
    except core.LoginFatal:
        pass
    assert len(calls) == 2
    assert d.refreshed == 1 and saved
    assert any("刷新后仍没有进入系统" in m for m in logs)
