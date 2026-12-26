# -*- coding: utf-8 -*-
"""v1.2.1 的修复：记住登录、母猪综合查询的条数核对、猪只转移的场切换。不开浏览器，替换和页面打交道的函数。
真实浏览器 + 模拟平台的测试在开发时另外跑过（见 PR 说明）。"""

import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_core as core  # noqa: E402
import task_report as rp  # noqa: E402
import task_transfer as tr  # noqa: E402

LOGS = []


import pytest  # noqa: E402


@pytest.fixture(autouse=True)
def _logs(monkeypatch):
    LOGS.clear()
    monkeypatch.setattr(core, "LOG_HOOK", LOGS.append)


def test_url_shape_drops_values():
    u = "https://bpm.yingzi.com/app/?ticket=SECRET1&x=2#/home?token=SECRET2&tab=a"
    s = core._url_shape(u)
    assert "SECRET" not in s
    assert s == "bpm.yingzi.com/app/?ticket&x#/home?token&tab"


class FakeDriver:
    def __init__(self, cookies):
        self.cookies = cookies
        self.set = []
        self.current_url = "https://bpm.yingzi.com/#/home?code=SECRET9"

    def execute_cdp_cmd(self, cmd, params):
        if cmd == "Network.getAllCookies":
            return {"cookies": self.cookies}
        if cmd == "Network.setCookie":
            self.set.append(params)
            return {"success": True}
        raise RuntimeError(cmd)


def test_keep_login_save_persists_session_cookies_only(monkeypatch):
    cookies = [
        {"name": "SID", "value": "SECRET1", "domain": "bpm.yingzi.com", "path": "/", "secure": True,
         "httpOnly": True, "session": True, "expires": -1},
        {"name": "tk", "value": "SECRET2", "domain": ".yingzi.com", "path": "/", "secure": True,
         "session": True, "expires": -1},
        {"name": "keep", "value": "SECRET3", "domain": ".yingzi.com", "path": "/", "session": False,
         "expires": 9999999999},
        {"name": "other", "value": "SECRET4", "domain": ".example.com", "path": "/", "session": True},
    ]
    d = FakeDriver(cookies)
    calls = []

    def fake_js(driver, script, *a, **k):
        calls.append(script)
        if script is core.JS_AUTH_NAMES:
            return {"ls": [], "ss": ["accessToken"], "ck": [], "host": "bpm.yingzi.com"}
        if script is core.JS_SAVE_SS:
            return 3
        return None
    monkeypatch.setattr(core, "_js", fake_js)
    LOGS.clear()
    core.keep_login_save(d)
    names = sorted(p["name"] for p in d.set)
    assert names == ["SID", "tk"]                       # 只改平台的会话 Cookie
    host_only = next(p for p in d.set if p["name"] == "SID")
    assert "domain" not in host_only and host_only["url"] == "https://bpm.yingzi.com/"
    dom = next(p for p in d.set if p["name"] == "tk")
    assert dom["domain"] == ".yingzi.com" and dom["expires"] > 0
    text = "\n".join(LOGS)
    assert "SECRET" not in text                         # 日志里没有任何值
    assert "accessToken" in text and "SID" in text and "已改为保留 7 天" in text


def test_report_api_total_uses_query_with_dates(monkeypatch):
    g = {"name": "公司_断奶日期_2026-11-01~2026-11-30", "org": "公司",
         "filters": {"断奶日期": "2026-11-01 ~ 2026-11-30"}}
    f = lambda s, e: json.dumps({"filters": [{"value": f"'{s}'"}, {"value": f"'{e}'"}]})
    tpl = {"https://x/report/1/widgets/a/getdata": {"m": "POST", "u": "", "b": f("2026-11-01", "2026-11-30")},
           "https://x/report/1/widgets/b/getdata": {"m": "POST", "u": "", "b": f("2026-11-01", "2026-11-30")},
           "https://x/report/1/widgets/c/getdata": {"m": "POST", "u": "", "b": f("2026-10-01", "2026-10-31")}}
    bodies = {"a": 5747, "b": 120, "c": 95082}
    monkeypatch.setattr(core, "api_templates", lambda d: tpl)
    monkeypatch.setattr(core, "api_body", lambda d, k: {"data": {"totalCount": str(bodies[k.split("/")[-2]])}})
    assert rp._api_query_total(None, g) == 5747


class FarmPage:
    """场选择框：页面稍后把场改成默认场一次（实测在我们选好之后），第二次选择后稳定。"""

    def __init__(self, revert_after_choose):
        self.text = "信宜场"
        self.revert = revert_after_choose
        self.chosen = 0

    def choose(self, name):
        self.chosen += 1
        self.text = name
        if self.revert:
            self.revert -= 1
            self.pending_revert = True
        else:
            self.pending_revert = False

    def read(self):
        if getattr(self, "pending_revert", False):
            self.pending_revert = False
            t, self.text = self.text, "信宜场"
            return t                                     # 第一次读到选好的，之后被改回
        return self.text


def _patch_farm(monkeypatch, page):
    monkeypatch.setattr(tr, "_farm_ctl", lambda d, t=None: "ctl")
    monkeypatch.setattr(tr, "_ctl_text", lambda d, c: page.read())
    monkeypatch.setattr(tr, "_is_farm_widget", lambda d, c: True)
    monkeypatch.setattr(tr, "_choose_farm_widget", lambda d, c, v: page.choose(v))
    monkeypatch.setattr(tr, "net_reset", lambda d: None)
    monkeypatch.setattr(tr, "net_state", lambda d: {"p": 0})
    monkeypatch.setattr(tr, "spinning", lambda d: False)
    monkeypatch.setattr(tr, "_js", lambda *a, **k: True)
    monkeypatch.setattr(tr, "_wait_farm_settled", lambda d, c: c)
    monkeypatch.setattr(tr.time, "sleep", lambda s: None)


def test_set_farm_reselects_when_page_reverts(monkeypatch):
    page = FarmPage(revert_after_choose=1)
    _patch_farm(monkeypatch, page)
    LOGS.clear()
    assert tr.set_farm(None, "金沙一场") == "金沙一场"
    assert page.chosen == 2
    assert any("在本页重新选择" in l for l in LOGS)


def test_set_farm_gives_up_after_three(monkeypatch):
    page = FarmPage(revert_after_choose=9)
    _patch_farm(monkeypatch, page)
    try:
        tr.set_farm(None, "金沙一场")
    except RuntimeError as e:
        assert "切换未生效" in str(e)
    else:
        raise AssertionError("应当报错")
    assert page.chosen == 3
