import os
import task_transfer as tr
import schedule_plan as sp


def test_tags():
    assert tr.inout_tag("古平场") == ""
    assert tr.inout_tag("古平场", "不限", "") == ""
    assert tr.inout_tag("古平场", tr.QUERY_FARM, "") == "只看转出"
    assert tr.inout_tag("古平场", "", "古平场") == "只看转入"
    assert tr.inout_tag("古平场", tr.QUERY_FARM, "金沙一场") == "转出至金沙一场"
    assert tr.inout_tag("古平场", "金沙一场", tr.QUERY_FARM) == "从金沙一场转入"
    assert tr.inout_tag("古平场", "金沙一场", "") == "转出场金沙一场"


def test_make_group_and_folder(tmp_path):
    g0 = tr.make_group("古平场", "2026-12-01", "2026-12-31")
    assert "转出场" not in g0["filters"] and "转入场" not in g0["filters"]
    g1 = tr.make_group("古平场", "2026-12-01", "2026-12-31", tr.QUERY_FARM, "金沙一场")
    assert g1["filters"]["转出场"] == "古平场" and g1["filters"]["转入场"] == "金沙一场"
    tr.CONFIG["DOWNLOAD_DIR"] = str(tmp_path)
    f0, f1 = tr.task_folder(g0), tr.task_folder(g1)
    assert f0 != f1 and os.path.basename(f1).startswith("猪只转移_古平场_转出至金沙一场_")


def test_schedule_keeps_inout():
    import datetime
    out = []
    sp._expand_one({"kind": "transfer", "farm": "古平场", "split": False, "out": "古平场"},
                   datetime.date(2026, 12, 1), datetime.date(2026, 12, 31), out)
    assert out[0][1]["out"] == "古平场" and "inn" not in out[0][1]
    assert "转出场 古平场" in sp.template_desc({"kind": "transfer", "farm": "古平场", "out": "古平场"})
