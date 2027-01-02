import os
import openpyxl
import pandas as pd
import combo_gilt as cg
import task_transfer as tr


def _xlsx(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(path)
    return path


def _summary(folder, rows):
    os.makedirs(folder, exist_ok=True)
    head = ["单据编号", "转移方式", "转移类型", "转移时间", "转出场", "转入场", "国标编码", "品种品系", "性别"]
    return _xlsx(os.path.join(folder, tr.SUMMARY_NAME),
                 {"转移记录": [["单据编号"], ["X"]], "档案明细": [head] + rows})


def test_pipeline_offline(tmp_path):
    f1 = _summary(str(tmp_path / "a"), [
        ["ZYIN1", "公司内调拨", "转入", "2026-10-03", "古平后备场", "金沙一场", "ddly26001", "大白", "母"],
        ["ZYIN1", "公司内调拨", "转入", "2026-10-03", "古平后备场", "金沙一场", "DDLY26002", "大白", "母"],
        ["ZYIN2", "公司内调拨", "转入", "2026-10-05", "郭祥一场", "金沙一场", "DDLY26003", "长白", "母"]])
    f2 = _summary(str(tmp_path / "b"), [
        ["ZYIN3", "公司内调拨", "转入", "2026-10-09", "龙马后备场", "金沙二场", "DDLY26004", "大白", "母"]])
    det = pd.concat([cg.read_transfer_detail(os.path.dirname(f)) for f in (f1, f2)], ignore_index=True)
    sel = cg.select_source(det, ["古平后备场", "龙马后备场"])
    assert len(sel) == 3
    assert cg.codes_of(sel) == ["ddly26001", "DDLY26002", "DDLY26004"]
    g = _xlsx(str(tmp_path / "g.xlsx"), {"Sheet1": [
        ["序号", "国标编码", "测定猪场", "结测日期", "达100kg日龄", "背膘"],
        [1, "DDLY26001", "场", "2026-06-01", 160, 10.1],
        [2, "DDLY26001", "场", "2026-08-01", 158, 10.5],
        [3, "DDLY26004", "场", "2026-07-01", 162, 11.0]]})
    e = _xlsx(str(tmp_path / "e.xlsx"), {"Sheet1": [
        ["序号", "国标编码", "品种", "父系指数", "母系指数"], [1, "DDLY26002", "大白", 101, 99], [2, "DDLY26004", "大白", 103, 97]]})
    table, stats = cg.build_table(sel, cg.read_sheet(g), cg.read_sheet(e))
    assert len(table) == 3 and stats == {"生长": 2, "育种值": 2}
    row1 = table[table["国标编码"].str.upper() == "DDLY26001"].iloc[0]
    assert row1["生长_达100kg日龄"] == 158                     # 取结测日期最新的一条
    assert pd.isna(row1["育种值_父系指数"])
    assert "生长_国标编码" not in table.columns
    t = cg.make_task("2026-10-01", "2026-10-31", ["金沙一场"], ["古平后备场"], fmt="csv")
    from fpf.pipeline import export_data
    out = export_data(table, cg.out_path(t, str(tmp_path)), "csv")
    assert os.path.basename(out) == "转群_后备场至母猪场_生长_育种值_2026-10.csv" and os.path.isfile(out)
    out2 = export_data(table, cg.out_path(dict(t, fmt="rds"), str(tmp_path)), "rds")
    assert os.path.getsize(out2) > 0


def test_download_task_orchestration(tmp_path, monkeypatch):
    import task_genetic as gn
    import task_ebv as ev
    import yz_core as core
    folders = {}
    for farm, rows in (("金沙一场", [["ZYIN1", "调拨", "转入", "2026-10-03", "古平后备场", "金沙一场", "DDLY26001", "大白", "母"]]),
                       ("金沙二场", [["ZYIN2", "调拨", "转入", "2026-10-03", "郭祥一场", "金沙二场", "DDLY26009", "大白", "母"]])):
        folders[farm] = os.path.dirname(_summary(str(tmp_path / farm), rows))
    calls = []
    monkeypatch.setattr(tr, "skip_info", lambda g: (folders["金沙一场"], 1) if g["filters"]["所在场"] == "金沙一场" else None)
    monkeypatch.setattr(tr, "download_one_group", lambda d, g: calls.append(("tr", g["filters"])) or
                        {"path": folders[g["filters"]["所在场"]]})
    gpath = _xlsx(str(tmp_path / "g.xlsx"), {"S": [["序号", "国标编码", "结测日期", "达100kg日龄"], [1, "DDLY26001", "2026-08-01", 158]]})
    epath = _xlsx(str(tmp_path / "e.xlsx"), {"S": [["序号", "国标编码", "父系指数"], [1, "DDLY26001", 101]]})
    monkeypatch.setattr(gn, "download_task", lambda d, t: calls.append(("gn", t["codes"])) or {"path": gpath})
    monkeypatch.setattr(ev, "download_task", lambda d, t: calls.append(("ev", t["codes"])) or {"path": epath})
    for a in (tr.ADAPTER, gn.ADAPTER, ev.ADAPTER):
        monkeypatch.setattr(a, "enter", lambda d, a=a: calls.append(("enter", a.title)))
    monkeypatch.setattr(core, "check_stop", lambda: None)
    cg.CONFIG["DOWNLOAD_DIR"] = str(tmp_path / "out")
    t = cg.make_task("2026-10-01", "2026-10-31", ["金沙一场", "金沙二场"], ["古平后备场"], fmt="csv")
    res = cg.download_task(None, t)
    assert res["total"] == 1 and res["stats"] == {"生长": 1, "育种值": 1}
    assert os.path.isfile(res["path"])
    tr_calls = [c for c in calls if c[0] == "tr"]
    assert len(tr_calls) == 1 and "转入场" not in tr_calls[0][1] and "转出场" not in tr_calls[0][1]   # 都不限
    assert ("gn", ["DDLY26001"]) in calls and ("ev", ["DDLY26001"]) in calls


def test_schedule_gilt():
    import datetime
    import schedule_plan as sp
    out = []
    sp._expand_one({"kind": "gilt", "sow": ["金沙一场"], "src_type": "后备场", "growth": True, "ebv": False},
                   datetime.date(2026, 10, 1), datetime.date(2026, 12, 31), out)
    assert [o[1]["start"] for o in out] == ["2026-10-01", "2026-11-01", "2026-12-01"]
    assert "转群个体性能" in sp.template_desc({"kind": "gilt", "sow": ["a"], "growth": True, "ebv": True})


def test_step_events_on_failure(tmp_path, monkeypatch):
    import pytest
    import task_genetic as gn
    import yz_core as core
    folder = os.path.dirname(_summary(str(tmp_path / "a"),
                                      [["ZYIN1", "调拨", "转入", "2026-10-03", "古平后备场", "金沙一场", "DDLY26001", "大白", "母"]]))
    monkeypatch.setattr(tr, "skip_info", lambda g: (folder, 5))
    monkeypatch.setattr(gn, "download_task", lambda d, t: (_ for _ in ()).throw(RuntimeError("平台没响应")))
    monkeypatch.setattr(gn.ADAPTER, "enter", lambda d: None)
    monkeypatch.setattr(core, "check_stop", lambda: None)
    ev_ = []
    monkeypatch.setattr(cg, "STEP_HOOK", lambda k, s, i: ev_.append((k, s, i.get("count"))))
    t = cg.make_task("2026-10-01", "2026-10-31", ["金沙一场"], ["古平后备场"])
    assert [k for k, _ in cg.steps(t)] == ["tr:金沙一场", "sel", "growth", "ebv", "merge"]
    with pytest.raises(RuntimeError):
        cg.download_task(None, t)
    assert ev_[0] == ("", "reset", None)
    assert ("tr:金沙一场", "ok", "5 张单") in ev_ and ("sel", "ok", "1 头") in ev_
    assert ev_[-1][:2] == ("growth", "fail")


def test_xlsx_and_raw(tmp_path):
    import openpyxl as ox
    t = cg.make_task("2026-10-01", "2026-10-31", ["公猪站A"], ["古平后备场"], fmt="xlsx", dest="公猪站")
    df = pd.DataFrame({"国标编码": ["DDLY26001"], "生长_达100kg日龄": [158]})
    out = cg.export_table(df, cg.out_path(t, str(tmp_path)), "xlsx")
    assert os.path.basename(out) == "转群_后备场至公猪站_生长_育种值_2026-10.xlsx"
    assert ox.load_workbook(out)["明细"]["A2"].value == "DDLY26001"
    src = tmp_path / "g.xlsx"
    src.write_bytes(b"x")
    folder, n = cg.copy_raw(t, [(str(src), None), (str(src), "转移明细_公猪站A_2026-10.xlsx"), (None, "x")],
                            base=str(tmp_path))
    assert n == 2 and sorted(os.listdir(folder)) == ["g.xlsx", "转移明细_公猪站A_2026-10.xlsx"]
    assert folder.endswith(os.path.join("原始数据", "2026-10"))


def test_select_source_filters_dest():
    df = pd.DataFrame({"转出场": ["古平后备场", "金沙一场", "古平后备场"], "转入场": ["金沙一场", "外部客户", "龙马一场"],
                       "国标编码": ["DDLY26001", "DDLY26002", "DDLY26003"]})
    out = cg.select_source(df, ["古平后备场"], ["金沙一场"])
    assert list(out["国标编码"]) == ["DDLY26001"]                 # 查询场自己转出的、转到别的场的都去掉
