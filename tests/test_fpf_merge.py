# -*- coding: utf-8 -*-
"""下载后整理成 R 文件：合并下载文件夹里所有同类数据（重复下载的只用最新的），参数用「数据处理」页的设置。"""

import json
import os
import sys
import time

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import app_fpf  # noqa: E402


def _xlsx(path, rows, extra_sheet=None):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb = openpyxl.Workbook()
    for r in rows:
        wb.active.append(r)
    if extra_sheet:
        ws = wb.create_sheet("说明")
        for r in extra_sheet:
            ws.append(r)
    wb.save(path)
    return path


def _touch(path, t):
    os.utime(path, (t, t))


@pytest.fixture(autouse=True)
def no_user_cfg(monkeypatch, tmp_path):
    from fpf import schema
    from fpf import breed
    monkeypatch.setattr(app_fpf, "CONFIG_PATH", str(tmp_path / "cfg.json"))
    monkeypatch.setattr(schema, "ALIAS_PATH", str(tmp_path / "alias.json"))
    monkeypatch.setattr(schema, "BASELINE_PATH", str(tmp_path / "baseline.json"))
    monkeypatch.setattr(breed, "RULES_PATH", str(tmp_path / "rules.json"))


def test_collect_sow_groups_and_overlap(tmp_path):
    root = tmp_path / "母猪综合查询"
    p = lambda sub, name: str(root / sub / name)                       # noqa: E731
    jan = _xlsx(p("配种日期/2026", "母猪综合查询_公司A_配种日期_2026-01-01~2026-01-31_10条.xlsx"), [["x"]])
    old = _xlsx(p("配种日期/2026", "母猪综合查询_公司A_配种日期_2026-12-01~2026-12-20_5条.xlsx"), [["x"]])
    new = _xlsx(p("配种日期/2026", "母猪综合查询_公司A_配种日期_2026-12-01~2026-12-26_8条.xlsx"), [["x"]])
    other = _xlsx(p("配种日期/2026", "母猪综合查询_公司B_配种日期_2026-12-01~2026-12-26_3条.xlsx"), [["x"]])
    seg = root / "配种日期" / "2026" / "母猪综合查询_公司A_配种日期_2026-06-01~2026-06-30_分段"
    s1 = _xlsx(str(seg / "第1段.xlsx"), [["x"]])
    s2 = _xlsx(str(seg / "第2段.xlsx"), [["x"]])
    wean = _xlsx(p("断奶日期", "母猪综合查询_断奶日期_2026-01-01~2026-01-31_4条.xlsx"), [["x"]])
    _xlsx(p("配种日期", "下载记录.xlsx"), [["x"]])                              # 不是数据文件
    _touch(old, time.time() - 3600)
    groups = {g: (files, note) for g, files, note in app_fpf.collect("sow", str(root))}
    assert set(groups) == {"配种", "断奶"}
    files, note = groups["配种"]
    assert files == [jan, s1, s2, new, other]                       # 按日期先后；重叠的旧文件没用
    assert "1 个文件" in note and os.path.basename(old) in note
    assert groups["断奶"][0] == [wean]


def test_collect_transfer_and_archive_keep_newest(tmp_path):
    t = tmp_path / "猪只转移"
    a = _xlsx(str(t / "202601" / "ZYOUT1_转出_集团外销售_甲场-无_生产母猪_2头_20260105.xlsx"), [["x"]])
    b = _xlsx(str(t / "202602" / "ZYOUT1_转出_集团外销售_甲场-无_生产母猪_2头_20260105.xlsx"), [["x"]])
    c = _xlsx(str(t / "202602" / "ZYOUT2_转出_集团外销售_甲场-无_生产母猪_3头_20260206.xlsx"), [["x"]])
    i = _xlsx(str(t / "202602" / "ZYIN3_转入_公司内调拨_乙场-甲场_后备公猪+后备母猪_81头_20261115.xlsx"), [["x"]])
    _xlsx(str(t / "202602" / "猪只转移汇总表.xlsx"), [["x"]])
    _touch(a, time.time() - 3600)
    groups = app_fpf.collect("transfer", str(t))
    assert [g for g, _, _ in groups] == ["转入", "转出"]              # 转入、转出分开合并
    assert groups[0][1] == [i]
    assert sorted(groups[1][1]) == sorted([b, c]) and "1 个" in groups[0][2]

    s = tmp_path / "母猪档案"
    o = _xlsx(str(s / "母猪档案_大庆一场_后备生产阶段_2条_20261101_0805.xlsx"), [["x"]])
    n = _xlsx(str(s / "母猪档案_大庆一场_后备生产阶段_3条_20261201_0900.xlsx"), [["x"]])
    m = _xlsx(str(s / "母猪档案_大庆一场_妊娠阶段_3条_20261101_0900.xlsx"), [["x"]])
    [(_, files, note)] = app_fpf.collect("archive", str(s))
    assert sorted(files) == sorted([n, m]) and o not in files and "旧档案" in note


def test_collect_nothing():
    assert app_fpf.collect("transfer", "/没有这个文件夹") == []
    assert app_fpf.after_download("genetic", "/x", print) == []


def test_after_download_whole_folder_and_skip_when_unchanged(tmp_path):
    t = tmp_path / "猪只转移"
    _xlsx(str(t / "202601" / "ZYOUT1_转出_集团外销售_金沙一场-无_生产母猪_2头_20260105.xlsx"),
          [["耳号", "品种品系"], ["A1", "S332"], ["A2", "托美"]])
    _xlsx(str(t / "202602" / "ZYOUT2_转出_集团外销售_金沙一场-无_生产母猪_1头_20260205.xlsx"),
          [["耳号", "品种品系"], ["A3", "S332"]], extra_sheet=[["说明", "不是数据"]])
    _xlsx(str(t / "202602" / "ZYIN3_转入_公司内调拨_古平场-金沙一场_后备母猪_1头_20260215.xlsx"),
          [["耳号", "品种品系"], ["B1", "S332"]])
    lines = []
    out = app_fpf.after_download("transfer", str(t), lines.append)
    assert out == [str(t / "猪只转移_转入.rds"), str(t / "猪只转移_转出.rds")]
    assert all(os.path.getsize(o) > 50 for o in out)
    assert any("猪只转移_转出.rds" in ln and "2 个文件" in ln for ln in lines)
    lines.clear()
    assert app_fpf.after_download("transfer", str(t), lines.append) == []         # 没有新数据：跳过
    assert any("没有新下载的数据" in ln for ln in lines)
    assert app_fpf.after_download("transfer", str(t), lines.append, force=True) == out


def test_after_download_no_false_alarm_between_in_and_out(tmp_path):
    """实际出过的问题（v1.6.2）：下载后整理时转入、转出共用一条「上次的表头」，转出拿转入的表头比，误报改名/缺列。"""
    t = tmp_path / "猪只转移"
    _xlsx(str(t / "ZYIN1_转入_公司内调拨_古平场-金沙一场_后备母猪_1头_20261115.xlsx"),
          [["序号", "耳号", "品种品系", "原场猪只种类", "本场猪只种类", "转入数量"], [1, "A1", "S332", "后备母猪", "后备母猪", 1]])
    _xlsx(str(t / "ZYOUT2_转出_集团外销售_金沙一场-无_生产母猪_1头_20261102.xlsx"),
          [["序号", "耳号", "品种品系", "猪只种类", "转出数量"], [1, "B1", "S332", "生产母猪", 1]])
    for _ in range(2):
        alerts = []
        assert len(app_fpf.after_download("transfer", str(t), lambda s: None, alerts, force=True)) == 2
        assert alerts == []
    assert not list(t.glob("*列变化记录*"))
    log = (t / "猪只转移_转出.log").read_text(encoding="utf-8")            # 每组结果旁边一份同名日志
    assert "已导出" in log and "ZYOUT2" in log and "ZYIN1" not in log
    assert (t / "猪只转移_转入.log").exists()


def _csv_cfg(extra=None):
    cfg = {"transfer": dict({"format": "csv"}, **(extra or {}))}
    with open(app_fpf.CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f)


def test_default_reads_first_sheet_only(tmp_path):
    import pandas as pd
    _csv_cfg()
    t = tmp_path / "猪只转移"
    _xlsx(str(t / "ZY1_调拨_汽运_甲场-乙场_后备母猪_2头_20260105.xlsx"),
          [["耳号", "品种品系"], ["A1", "S332"]], extra_sheet=[["耳号", "品种品系"], ["B1", "托美"]])
    out = app_fpf.after_download("transfer", str(t), lambda s: None)
    assert out == [str(t / "猪只转移_调拨.csv")]
    assert len(pd.read_csv(out[0], encoding="utf-8-sig")) == 1                     # 默认只读第一个工作表


def test_after_download_uses_tab_settings(tmp_path):
    import pandas as pd
    _csv_cfg({"sheet": "全部"})
    t = tmp_path / "猪只转移"
    _xlsx(str(t / "ZY1_调拨_汽运_甲场-乙场_后备母猪_2头_20260105.xlsx"),
          [["耳号", "品种品系"], ["A1", "S332"]], extra_sheet=[["耳号", "品种品系"], ["B1", "托美"]])
    out = app_fpf.after_download("transfer", str(t), lambda s: None)
    assert len(pd.read_csv(out[0], encoding="utf-8-sig")) == 2                     # 「全部」：两张表都读


def test_after_download_failure_does_not_raise(tmp_path):
    s = tmp_path / "母猪档案"
    _xlsx(str(s / "母猪档案_大庆一场_后备生产阶段_2条_20261101_0805.xlsx"), [["耳号"], ["B1"]])   # 缺「品种品系」
    lines = []
    assert app_fpf.after_download("sow", str(s), lines.append) == []
    assert any("整理失败" in ln for ln in lines)


def test_command_line_detection():
    assert app_fpf.is_command_line(["--cli", "a.xlsx", "-o", "b.rds"])
    assert app_fpf.is_command_line(["--judge", "S332"])
    assert not app_fpf.is_command_line(["--run-schedule"])


def test_after_download_sow_end_to_end(tmp_path):
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import test_schema as ts
    root = tmp_path / "母猪综合查询"
    (root / "配种日期").mkdir(parents=True)
    for m in (1, 2):
        last = 31 if m == 1 else 28
        ts._write(str(root / "配种日期" / f"母猪综合查询_公司_配种日期_2026-{m:02d}-01~2026-{m:02d}-{last}_6条.xlsx"),
                  ts._std_header(), ts._sow_rows(6, m))
    alerts = []
    out = app_fpf.after_download("report", str(root), lambda s: None, alerts)
    assert out == [str(root / "母猪综合查询_配种.rds")]
    assert os.path.exists(str(root / "母猪综合查询_配种_完整合并.rds")) and not alerts


def test_after_kinds_match_downloader_kinds():
    """v1.5.0 的问题：母猪档案在下载器里的键是 "sow"，写成了 "sowfile"，点开始后取不到文件夹、下载线程没启动。"""
    pytest.importorskip("tkinter")
    import app_gui
    assert set(app_gui.AFTER_KINDS) <= set(app_gui.KINDS)
    assert set(app_fpf.AFTER_KINDS) == set(app_gui.AFTER_KINDS)


def test_pipeline_split_transfer_by_type(tmp_path):
    """数据处理页：猪只转移按转入 / 转出分别导出。"""
    import pandas as pd
    from fpf.pipeline import run_pipeline
    d = tmp_path / "t"
    # 真实格式：转入单和转出单的表头本来就不同，分开合并时不应报警
    _xlsx(str(d / "ZYIN1_转入_公司内调拨_古平场-金沙一场_后备母猪_2头_20261115.xlsx"),
          [["序号", "耳号", "品种品系", "原场猪只种类", "本场猪只种类", "转入数量"],
           [1, "A1", "S332", "后备母猪", "后备母猪", 1], [2, "A2", "托美", "后备母猪", "后备母猪", 1]])
    _xlsx(str(d / "ZYOUT2_转出_集团外销售_金沙一场-无_生产母猪_1头_20261102.xlsx"),
          [["序号", "耳号", "品种品系", "猪只种类", "转出数量"], [1, "B1", "S332", "生产母猪", 1]])
    out = str(tmp_path / "结果" / "转移.csv")
    df, written = run_pipeline([str(d)], task="transfer", out_path=out, fmt="csv",
                               options={"split_by_type": True}, log=lambda s: None, baseline=False)
    paths = df.attrs["written_all"]
    assert df.attrs["schema_alerts"] == []                                     # 不再误报表头不一致
    assert [os.path.basename(p) for p in paths] == ["转移_转入.csv", "转移_转出.csv"] and written == paths[0]
    assert len(pd.read_csv(paths[0], encoding="utf-8-sig")) == 2
    assert len(pd.read_csv(paths[1], encoding="utf-8-sig")) == 1
    assert not os.path.exists(out)
    # 输出名本来就以 _转入 结尾：不重复加
    df, written = run_pipeline([str(d)], task="transfer", out_path=str(tmp_path / "结果" / "清洗_转入.csv"),
                               fmt="csv", options={"split_by_type": True}, log=lambda s: None, baseline=False)
    assert [os.path.basename(p) for p in df.attrs["written_all"]] == ["清洗_转入.csv", "清洗_转出.csv"]
    assert os.path.basename(df.attrs["out_base"]) == "清洗.csv"               # 回填输出框、日志名用它，不带 _转入
    # 不勾选：照旧一个文件
    df, written = run_pipeline([str(d)], task="transfer", out_path=out, fmt="csv",
                               log=lambda s: None, baseline=False)
    assert written == out and len(pd.read_csv(out, encoding="utf-8-sig")) == 3


# --------------------------------------------------------------------------- 遗传性状 / 育种值 / 系谱：只合并
def test_merge_only_genetic_whole_folder(tmp_path):
    import pandas as pd
    _csv_cfg()                                                            # 只影响猪只转移，这里用默认 rds
    root = tmp_path / "遗传性状查询"
    hdr = ["序号", "国标编码", "测定猪场", "达100kg日龄", "背膘(mm)"]
    old = _xlsx(str(root / "生长性状" / "2026年" / "10月" / "遗传性状_生长性状_全部场_2026-10-01~2026-10-31_3条.xlsx"),
                [hdr, [1, "CN1", "甲", 160, 10.1], [2, "CN2", "甲", 158, 9.8], [3, "CN3", "乙", 162, 11.0]])
    new = _xlsx(str(root / "生长性状" / "2026年" / "10月" / "遗传性状_生长性状_乙_2026-10-01~2026-10-31_1条.xlsx"),
                [["系谱查询结果"], ["序号", "国标编码", "测定猪场", "达100kg日龄", "背膘（mm）"], [1, "CN3", "乙", 161, 10.9]])
    seg = root / "生长性状" / "2026年" / "遗传性状_生长性状_全部场_2026-11-01~2026-12-26_分段"
    s1 = _xlsx(str(seg / "遗传性状_生长性状_全部场_2026-11-01~2026-11-30_1条.xlsx"), [hdr, [1, "CN4", "甲", 159, 10.0]])
    _xlsx(str(root / "生长性状" / ".遗传性状_临时" / "遗传性状_x.xlsx"), [hdr, [1, "CNX", "甲", 1, 1]])   # 下载中的临时文件
    _touch(old, time.time() - 7200)
    _touch(new, time.time() - 3600)
    groups = app_fpf.collect("genetic", str(root))
    assert [(g, len(f)) for g, f, _ in groups] == [("生长性状", 3)] and groups[0][1][-1] == s1
    alerts = []
    out = app_fpf.after_download("genetic", str(root), lambda s: None, alerts)
    assert out == [str(root / "遗传性状_生长性状.rds")] and not alerts
    from fpf.pipeline import run_pipeline
    df, _ = run_pipeline(groups[0][1], task="genetic", log=lambda s: None, baseline=False)
    assert sorted(df["国标编码"]) == ["CN1", "CN2", "CN3", "CN4"]           # 去重：CN3 只留一行
    assert df.loc[df["国标编码"] == "CN3", "达100kg日龄"].item() == 161       # 留的是新下载的
    assert list(df["序号"]) == [1, 2, 3, 4]


def test_merge_only_groups_ebv_by_tab_and_pedigree(tmp_path):
    e = tmp_path / "育种值查询"
    _xlsx(str(e / "2026年" / "12月" / "育种值_按个体_国标2个.xlsx"), [["国标编码", "TPI"], ["A", 1], ["B", 2]])
    _xlsx(str(e / "2026年" / "12月" / "育种值_按批次_国标1个.xlsx"), [["国标编码", "TPI"], ["C", 3]])
    assert sorted(g for g, _, _ in app_fpf.collect("ebv", str(e))) == ["按个体", "按批次"]
    p = tmp_path / "系谱查询"
    _xlsx(str(p / "系谱_国标2个.xlsx"), [["国标编码", "父亲国标", "查询场"], ["A", "F1", "甲"], ["B", "F2", "甲"]])
    out = app_fpf.after_download("pedigree", str(p), lambda s: None)
    assert out == [str(p / "系谱.rds")]


def test_id_column_skips_parents():
    from fpf.merge_only import id_column
    assert id_column(["序号", "父亲国标编码", "国标编码"]) == "国标编码"
    assert id_column(["序号", "母亲国标号", "个体国标"]) == "个体国标"
    assert id_column(["序号", "耳号"]) is None


def test_merge_only_tab_options(tmp_path):
    """数据处理页的遗传性状 / 育种值 / 系谱页签：文件按修改时间读，可关闭去重。"""
    from fpf.pipeline import run_pipeline
    d = tmp_path / "育种值"
    new = _xlsx(str(d / "a" / "育种值_按个体_国标1个.xlsx"), [["国标编码", "TPI"], ["A", 9]])
    old = _xlsx(str(d / "b" / "育种值_按个体_国标2个.xlsx"), [["国标编码", "TPI"], ["A", 1], ["B", 2]])
    _touch(old, time.time() - 3600)                                     # 名字排在后面，但下载得早
    df, _ = run_pipeline([str(d)], task="ebv", log=lambda s: None, baseline=False)
    assert df.set_index("国标编码")["TPI"].to_dict() == {"A": 9, "B": 2}        # 保留新下载的 A
    df, _ = run_pipeline([str(d)], task="ebv", options={"dedupe": False}, log=lambda s: None, baseline=False)
    assert len(df) == 3


# --------------------------------------------------------------------------- 文件核对清单
def test_file_check_list_marks_odd_files(tmp_path):
    import csv
    from fpf.pipeline import run_pipeline
    t = tmp_path / "猪只转移"
    head = ["序号", "耳号", "品种品系", "猪只种类", "转出数量"]
    a = _xlsx(str(t / "ZYOUT1_转出_集团外销售_金沙一场-无_生产母猪_1头_20261101.xlsx"), [head, [1, "A1", "S332", "生产母猪", 1]])
    b = _xlsx(str(t / "ZYOUT2_转出_集团外销售_金沙一场-无_生产母猪_1头_20261102.xlsx"), [head, [1, "A2", "S332", "生产母猪", 1]])
    out = str(tmp_path / "结果" / "转出.csv")
    check = str(tmp_path / "结果" / "转出_文件核对.csv")
    run = lambda: run_pipeline([str(t)], task="transfer", out_path=out, fmt="csv",       # noqa: E731
                               log=lambda s: None, baseline_key="transfer_转出")
    run()
    assert not os.path.exists(check)                                       # 都一致：不生成
    # 新下载的文件多了一列（平台加列）
    c = _xlsx(str(t / "ZYOUT3_转出_集团外销售_金沙一场-无_生产母猪_1头_20261103.xlsx"),
              [head + ["胎龄"], [1, "A3", "S332", "生产母猪", 1, 3]])
    for i, p in enumerate((a, b, c)):
        _touch(p, 1_800_000_000 + i * 60)
    df, _ = run()
    with open(check, encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    assert len(rows) == 3 and df.attrs["schema_alerts"]
    by = {r["文件"]: r for r in rows}
    new = by[os.path.basename(c)]
    assert rows[0]["文件"] == new["文件"] or rows[0]["状态"] != "一致"     # 有问题的排在前面
    assert new["状态"] == "和上次不同" and "多出：胎龄" in new["和上次处理相比"] and new["列数"] == "6"
    assert new["和参照文件相比"] == "（参照文件）"
    old = by[os.path.basename(a)]
    assert old["状态"] == "和参照文件不同" and "缺少：胎龄" in old["和参照文件相比"] and old["列数"] == "5"
    assert old["完整路径"] == a and old["修改时间"]
    # 再整理一次：表头和上次一样了，文件之间仍不同 → 清单还在；把旧文件删掉、全都一致 → 清单删除
    run()
    assert os.path.exists(check)
    os.remove(a), os.remove(b)
    run()
    assert not os.path.exists(check)


# --------------------------------------------------------------------------- 数据处理页：自动命名
def test_auto_out_name_sow_and_transfer_split(tmp_path):
    """输出方式「自动命名」：文件名 = 功能_内容_数据里最早-最晚日期；猪只转移分转入 / 转出时各自按自己的日期。"""
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import test_schema as ts
    from fpf.pipeline import auto_out_name, run_pipeline
    src = tmp_path / "src"
    src.mkdir()
    ts._write(str(src / "a.xlsx"), ts._std_header(), ts._sow_rows(6, 1))
    out_dir = tmp_path / "输出"
    out_dir.mkdir()
    opts = {"data_type": "配种"}
    df, written = run_pipeline([str(src)], task="sow", options=opts, fmt="csv", log=lambda s: None, baseline=False,
                               out_path=lambda d: str(out_dir / auto_out_name("sow", d, opts)) + ".csv")
    name = os.path.basename(written)
    assert name.startswith("母猪综合查询_配种_2026") and name.endswith(".csv")
    assert os.path.basename(df.attrs["out_base"]) == name
    assert os.path.exists(str(out_dir / (name[:-4] + "_完整合并.csv")))

    d = tmp_path / "t"
    _xlsx(str(d / "ZYIN1_转入_公司内调拨_古平场-金沙一场_后备母猪_2头_20261115.xlsx"),
          [["序号", "耳号", "品种品系", "原场猪只种类", "本场猪只种类", "转入数量"],
           [1, "A1", "S332", "后备母猪", "后备母猪", 1], [2, "A2", "托美", "后备母猪", "后备母猪", 1]])
    _xlsx(str(d / "ZYOUT2_转出_集团外销售_金沙一场-无_生产母猪_1头_20261102.xlsx"),
          [["序号", "耳号", "品种品系", "猪只种类", "转出数量"], [1, "B1", "S332", "生产母猪", 1]])
    df, written = run_pipeline([str(d)], task="transfer", fmt="csv", options={"split_by_type": True},
                               log=lambda s: None, baseline=False,
                               out_path=lambda x: str(out_dir / auto_out_name("transfer", x)) + ".csv")
    names = [os.path.basename(p) for p in df.attrs["written_all"]]
    assert names == ["猪只转移_20261115_转入.csv", "猪只转移_20261102_转出.csv"]
    assert os.path.basename(df.attrs["out_base"]) == "猪只转移_20261102-20261115.csv"


def test_after_label_follows_format(tmp_path):
    """下载页「下载后整理成 … 文件」跟着数据处理页的导出格式。"""
    assert app_fpf.after_label("report") == "下载后整理成 R 文件（.rds）"
    with open(app_fpf.CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump({"sow": {"format": "csv"}, "genetic": {"format": "csv"}}, f)
    assert app_fpf.after_label("report") == "下载后整理成 CSV 文件（.csv）"
    assert app_fpf.after_label("genetic") == "下载后合并成 CSV 文件（.csv）"
    assert app_fpf.after_label("transfer") == "下载后整理成 R 文件（.rds）"
