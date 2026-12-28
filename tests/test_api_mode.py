# -*- coding: utf-8 -*-
"""接口模式（猪只转移、母猪综合查询）：不开浏览器，替换掉和页面打交道的函数，核对判断逻辑。
真实浏览器 + 模拟平台的测试在开发时另外跑过（见 PR 说明）。"""

import base64
import json
import os
import shutil
import sys

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_core as core  # noqa: E402
import task_report as rp  # noqa: E402
import task_transfer as tr  # noqa: E402

core.LOG_HOOK = lambda line: None
API = "https://api-fpf.yingzi.com/api/appservice/fpf/v1/bdv"


def G(m, last):
    return {"name": f"公司_配种日期_2026-{m:02d}-01~2026-{m:02d}-{last}", "org": "公司",
            "filters": {"配种日期": f"2026-{m:02d}-01 ~ 2026-{m:02d}-{last}"}}


def body(s, e):
    f = [{"name": "servdate", "operator": ">=", "value": f"'{s}'"}, {"name": "servdate", "operator": "<=", "value": f"'{e}'"}]
    return json.dumps({"downloadParamReqDtos": [{"param": {"filters": f}}, {"param": {"filters": f}}], "reportId": "1"})


def report_file(path, n, head="场"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["母猪生产综合查询"])
    ws.append(["耳号", "配种日期", "胎次", head])
    for i in range(n):
        ws.append([f"E{i}", "2026-01-01", i % 9, "龙马一场"])
    wb.save(path)
    return path


# ---------------------------------------------------------------- 母猪综合查询
def test_swap_dates():
    tpl = {"s0": "2026-01-01", "e0": "2026-01-31"}
    out = rp._swap_dates(body("2026-01-01", "2026-01-31"), tpl, G(2, 28))
    assert out.count("2026-02-01") == 2 and out.count("2026-02-28") == 2 and "2026-01" not in out


@pytest.fixture
def learned(monkeypatch, tmp_path):
    rp.plan([G(1, 31), G(2, 28), G(3, 31), G(4, 30)])
    monkeypatch.setattr(rp, "ensure_report_frame", lambda d: None)
    b = body("2026-01-01", "2026-01-31")
    templates = {
        API + "/report/1/widgets/t0/getdata": {"m": "POST", "u": API + "/report/1/widgets/t0/getdata?reportAppKey", "b": b},
        API + "/report/1/widgets/t1/getdata": {"m": "POST", "u": API + "/report/1/widgets/t1/getdata?reportAppKey", "b": b},
        API + "/reportExportRecord": {"m": "POST", "u": API + "/reportExportRecord?reportAppKey", "b": b},
        API + "/reportExportRecord/{id}": {"m": "GET", "u": API + "/reportExportRecord/111?reportAppKey", "b": None},
    }
    monkeypatch.setattr(core, "api_templates", lambda d: templates)
    # 两个表格：只有 t1 的条数和页面一致，查条数要用它
    monkeypatch.setattr(core, "api_body", lambda d, k: {"data": {"totalCount": "3101" if "/t1/" in k else "99"}})
    ui = report_file(str(tmp_path / "ui.xlsx"), 3)
    rp.api_learn(None, G(1, 31), ui, 3101)
    return rp.API["tpl"][("公司", "配种日期")]


def test_learn_picks_matching_widget(learned):
    assert learned["cnt"].endswith("/t1/getdata") and learned["poll_id"] == "111"
    assert learned["header"] == [("母猪生产综合查询",), ("耳号", "配种日期", "胎次", "场")]


def test_submit_states(learned, monkeypatch):
    calls = []

    def fake_fetch(d, key, jobs, conc=4, timeout=180):
        calls.append((key, [json.loads(j["body"])["downloadParamReqDtos"][0]["param"]["filters"][0]["value"]
                            if "downloadParamReqDtos" in j["body"] else None for j in jobs]))
        if key.endswith("/getdata"):
            return [{"json": {"data": {"totalCount": n}}} for n in ("2802", "60000", "0")][:len(jobs)]
        return [{"json": {"data": {"id": "222"}}}]
    monkeypatch.setattr(core, "api_fetch", fake_fetch)
    assert rp._submit(None, learned, [G(2, 28), G(3, 31), G(4, 30)])
    p = rp.API["pending"]
    assert p[G(2, 28)["name"]]["id"] == "222" and p[G(3, 31)["name"]] == {"split": 60000}
    assert p[G(4, 30)["name"]] == {"total": 0}
    assert len(calls) == 2 and calls[1][1] == ["'2026-02-01'"]          # 只给没超上限、有数据的建导出任务


def test_iteration_checks_file(learned, monkeypatch, tmp_path):
    files = {"n": 5, "head": "场"}

    def fake_fetch(d, key, jobs, conc=4, timeout=180):
        if key.endswith("/getdata"):
            return [{"json": {"data": {"totalCount": "5"}}} for _ in jobs]
        if key.endswith("/reportExportRecord"):
            return [{"json": {"data": {"id": str(300 + i)}}} for i, _ in enumerate(jobs)]
        assert "/reportExportRecord/30" in jobs[0]["url"]                  # 查进度用新任务的编号
        return [{"json": {"data": {"exportStatus": 2, "ossUploadUrl": "https://oss/x.xlsx"}}}]
    monkeypatch.setattr(core, "api_fetch", fake_fetch)
    monkeypatch.setattr(rp, "_js", lambda *a, **k: True)
    monkeypatch.setattr(rp, "list_xlsx", lambda: set())

    def new_file(before, timeout):
        return report_file(str(tmp_path / f"dl{len(os.listdir(tmp_path))}.xlsx"), files["n"], files["head"])
    monkeypatch.setattr(rp, "_wait_new_xlsx", new_file)
    path, rows, total = rp.api_iteration(None, G(2, 28))
    assert rows == total == 5 and os.path.exists(path)
    assert G(3, 31)["name"] in rp.API["pending"]                          # 后面一段已经提前提交
    files["n"] = 4                                                        # 行数和平台条数不一致 → 改回页面导出
    assert rp.api_iteration(None, G(3, 31)) is None
    files.update(n=5, head="别的列")                                     # 表头不同 → 改回页面导出，并停用接口模式
    assert rp.api_iteration(None, G(4, 30)) is None
    assert ("公司", "配种日期") not in rp.API["tpl"]


def test_iteration_split_and_lost_template(learned, monkeypatch):
    monkeypatch.setattr(core, "api_fetch", lambda d, key, jobs, conc=4, timeout=180:
                        [{"json": {"data": {"totalCount": "95037"}}} for _ in jobs])
    with pytest.raises(rp.NeedSplit) as e:
        rp.api_iteration(None, G(2, 28))
    assert e.value.total == 95037
    monkeypatch.setattr(core, "api_fetch", lambda *a, **k: None)          # 页面刷新过：模板没了
    assert rp.api_iteration(None, G(5, 31)) is None and not rp.API["tpl"]    # 5 月不在计划里，还没提交过


def test_iteration_falls_back_to_page(monkeypatch):
    rp.plan([G(1, 31)])
    rp.API["tpl"].clear()
    monkeypatch.setattr(rp, "download_iteration", lambda d, g, known_total=None: ("页面导出的文件", 1, 1))
    monkeypatch.setattr(rp, "api_learn", lambda *a: None)
    assert rp.iteration(None, G(1, 31)) == ("页面导出的文件", 1, 1)


# ---------------------------------------------------------------- 猪只转移
def test_id_map(monkeypatch):
    monkeypatch.setattr(core, "api_body", lambda d, s: {"data": {"list": [
        {"id": "1", "outNumber": "ZYOUT1", "srcfarmName": "金沙一场"},
        {"id": "2", "outNumber": "ZYOUT2", "srcfarmName": "金沙一场"}]}})
    m = tr.id_map(None)
    assert m["ZYOUT1"] == "1" and m["ZYOUT2"] == "2" and "金沙一场" not in m   # 多张单据共有的值不能用来对应


def test_transfer_learn(monkeypatch, tmp_path):
    ui = report_file(str(tmp_path / "ui.xlsx"), 3)
    same = open(ui, "rb").read()
    other = open(report_file(str(tmp_path / "o.xlsx"), 2), "rb").read()
    key = "https://api/saleTransfer/exportDetail/{id}"
    monkeypatch.setattr(core, "api_templates", lambda d: {key: {"m": "GET", "u": "https://api/saleTransfer/exportDetail/77?id=77", "b": None}})
    monkeypatch.setattr(tr, "id_map", lambda d: {"ZYOUT1": "77"})
    for data, ok in ((other, False), (same, True)):
        tr.api_reset()
        tr.API["off"] = ""
        monkeypatch.setattr(core, "api_fetch", lambda d, k, jobs, c=4, t=180, data=data: [{"b64": base64.b64encode(data).decode()}])
        tr.api_learn(None, {"单据编号": "ZYOUT1"}, ui)
        assert tr.API["verified"] is ok
    assert tr.API["url"].replace(tr.API["tpl_id"], "88") == "https://api/saleTransfer/exportDetail/88?id=88"


def test_stale_template_leaves_no_half_records(learned, monkeypatch, tmp_path):
    """实际出过的问题（v1.6.1）：换了浏览器后沿用旧导出方式，查完条数、建导出任务失败，
    后面两段只留下「有条数没编号」的记录，轮到时报 KeyError 'id'。"""
    def cnt_only(d, key, jobs, conc=4, timeout=180):
        if key.endswith("/getdata"):
            return [{"json": {"data": {"totalCount": "5"}}} for _ in jobs]
        return None                                                     # 新页面里没有建导出任务的请求
    monkeypatch.setattr(core, "api_fetch", cnt_only)
    assert rp.api_iteration(None, G(2, 28)) is None
    assert not rp.API["pending"]                                       # 不留半成品
    rp.api_learn(None, G(1, 31), report_file(str(tmp_path / "ui2.xlsx"), 3), 3101)   # 页面导出后重新记下

    def ok(d, key, jobs, conc=4, timeout=180):
        if key.endswith("/getdata"):
            return [{"json": {"data": {"totalCount": "5"}}} for _ in jobs]
        if key.endswith("/reportExportRecord"):
            return [{"json": {"data": {"id": str(400 + i)}}} for i, _ in enumerate(jobs)]
        return [{"json": {"data": {"ossUploadUrl": "https://oss/x.xlsx"}}}]
    monkeypatch.setattr(core, "api_fetch", ok)
    monkeypatch.setattr(rp, "_js", lambda *a, **k: True)
    monkeypatch.setattr(rp, "list_xlsx", lambda: set())
    monkeypatch.setattr(rp, "_wait_new_xlsx", lambda b, t: report_file(str(tmp_path / f"d{len(os.listdir(tmp_path))}.xlsx"), 5))
    rp.API["pending"][G(3, 31)["name"]] = {"total": 5}                  # 万一还有半成品：重新提交，不报错
    assert rp.api_iteration(None, G(3, 31))[1] == 5


def test_plan_forgets_old_templates(learned):
    assert rp.API["tpl"]
    rp.plan([G(1, 31)])                                                # 新的一次运行 = 新浏览器
    assert not rp.API["tpl"] and not rp.API["pending"]


def test_download_and_read_retries_broken_file(monkeypatch, tmp_path):
    """实际出过「Bad magic number for file header」：读不了就重下一次，不直接退回页面导出。"""
    good = report_file(str(tmp_path / "good.xlsx"), 4)
    broken = tmp_path / "broken.xlsx"
    data = open(good, "rb").read()
    broken.write_bytes(data[:len(data) // 2] + b"\0" * 64 + data[-200:])       # 中间不完整、结尾还在
    files = iter([str(broken), good])
    clicks = []
    monkeypatch.setattr(rp, "_js", lambda d, js, url: clicks.append(url) or True)
    monkeypatch.setattr(rp, "list_xlsx", lambda: set())
    monkeypatch.setattr(rp, "_wait_new_xlsx", lambda before, t: next(files))
    monkeypatch.setattr(rp.time, "sleep", lambda s: None)
    path, rows, header, why = rp._download_and_read(None, "https://oss/x.xlsx")
    assert path == good and rows == 4 and why is None and len(clicks) == 2
    assert not broken.exists()


def test_calendar_left_blocked_by_right_panel(monkeypatch):
    """实际出过「日历面板未能翻到开始年月 2025-03」：左边面板不能晚于右边，三月是灰的。先挪右边再翻左边。"""
    st = {"left": (2026, 11), "right": (2026, 12)}

    def jump(driver, part, y, m):
        if part == "left":
            if y != st["left"][0]:                      # 选了年份：左边变成这一年 1 月，右边跟着变 2 月
                st.update(left=(y, 1), right=(y, 2))
            if (y, m) >= st["right"]:
                return False                            # 目标月份是灰的
            st["left"] = (y, m)
            return True
        if (y, m) <= st["left"]:
            return False
        st["right"] = (y, m)
        return True
    monkeypatch.setattr(rp, "_panel_jump_to", jump)
    monkeypatch.setattr(rp, "_navigate_panel_to", lambda *a: False)
    assert rp._goto_left(None, "left", "right", 2025, 3) and st["left"] == (2025, 3)
    st.update(left=(2026, 11), right=(2026, 12))
    assert rp._goto_left(None, "left", "right", 2026, 4) and st["left"] == (2026, 4)
