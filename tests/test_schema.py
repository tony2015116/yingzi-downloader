# -*- coding: utf-8 -*-
"""表头变化时的稳健性：多几列、改括号、加单位、换顺序、平台改名、单位不同；合并时提醒；完整合并数据。"""

import csv
import datetime
import os
import sys

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from fpf import schema  # noqa: E402


@pytest.fixture(autouse=True)
def _private_files(tmp_path, monkeypatch):
    """对照表、表头记录写到临时目录，不碰用户自己的。"""
    monkeypatch.setattr(schema, "ALIAS_PATH", str(tmp_path / "alias.json"))
    monkeypatch.setattr(schema, "BASELINE_PATH", str(tmp_path / "baseline.json"))


# --------------------------------------------------------------------------- 列名写法
@pytest.mark.parametrize("a,b", [
    ("分娩信息_分娩窝重（kg）", "分娩信息_分娩窝重(kg)"),
    ("分娩信息_分娩窝重（kg）", "分娩信息_分娩窝重"),
    ("分娩信息_分娩窝重", "分娩信息_分娩窝重 (KG)"),
    ("首配日龄", "首配日龄（天）"),
    ("配种信息_配种背膘", "配种信息_配种背膘(mm)"),
    ("断奶信息_断奶头数", "断奶信息_断奶头数 单位:头"),
    ("国标编码", " 国标编码 "),
])
def test_norm_key_same(a, b):
    assert schema.norm_key(a) == schema.norm_key(b)


@pytest.mark.parametrize("a,b", [
    ("配种信息_配种背膘", "配种信息_配种背膘测定结果"),
    ("分娩信息_活仔", "分娩信息_健仔"),
    ("配种信息_配种日期", "分娩信息_分娩日期"),
    ("后备信息_首配日期", "配种信息_配种日期"),
    ("离场信息_转入场(备注)", "离场信息_转入场"),          # 括号里不是单位：不去掉
])
def test_norm_key_different(a, b):
    assert schema.norm_key(a) != schema.norm_key(b)


def test_unit_of_and_factor():
    assert schema.unit_of("分娩信息_分娩窝重（kg）") == "kg"
    assert schema.unit_of("体重(g)") == "g"
    assert schema.unit_of("断奶信息_断奶头数") == ""
    assert schema.unit_factor("g", "kg") == pytest.approx(0.001)
    assert schema.unit_factor("cm", "mm") == pytest.approx(10)
    assert schema.unit_factor("头", "kg") is None


def test_resolve_levels_and_candidates():
    have = ["猪场", "分娩信息_分娩窝重(kg)", "分娩信息_活仔数", "配种信息_配种背膘测定"]
    r = schema.resolve(["猪场", "分娩信息_分娩窝重（kg）", "分娩信息_活仔", "配种信息_配种背膘测定结果"], have)
    assert r["猪场"].how == "exact"
    assert r["分娩信息_分娩窝重（kg）"].found == "分娩信息_分娩窝重(kg)" and r["分娩信息_分娩窝重（kg）"].how == "norm"
    assert r["分娩信息_活仔"].found == "分娩信息_活仔数" and r["分娩信息_活仔"].how == "alias"
    m = r["配种信息_配种背膘测定结果"]
    assert m.found is None and m.candidates == ["配种信息_配种背膘测定"]       # 很像也不自动用


def test_user_alias_roundtrip():
    t = schema.load_aliases()
    t.add("配种信息_配种背膘测定结果", "配种信息_配种背膘测定")
    schema.save_aliases(t)
    t2 = schema.load_aliases()
    assert t2.canonical("配种信息_配种背膘测定(mm)") == "配种信息_配种背膘测定结果"


def test_unify_reports_differences():
    old = ["猪场", "国标编码", "分娩信息_分娩窝重（kg）", "分娩信息_活仔", "旧列"]
    new = ["国标编码", "猪场", "分娩信息_分娩窝重(g)", "分娩信息_活仔数", "新列A", "旧列二"]
    u = schema.unify([old, new], ["1月.xlsx", "12月.xlsx"])
    assert u.ref == 1
    assert u.renames[0] == {"分娩信息_分娩窝重（kg）": "分娩信息_分娩窝重(g)", "分娩信息_活仔": "分娩信息_活仔数"}
    d = u.diffs[0]
    assert d.missing == ["新列A", "旧列二"] and d.added == ["旧列"]
    assert ("分娩信息_分娩窝重(g)", "kg", "g") in d.units
    assert ("旧列", "旧列二") in d.suspect
    text = "\n".join(schema.describe(d))
    assert "疑似改名" in text and "单位不同" in text


def test_baseline_alert(tmp_path):
    b = schema.SchemaBaseline()
    d, _ = b.compare("sow", ["A", "B"])
    assert d is None
    b.update("sow", ["A", "B"])
    d, when = schema.SchemaBaseline().compare("sow", ["A", "B（kg）", "C"])
    assert d.added == ["C"] and not d.missing and when


# --------------------------------------------------------------------------- 处理流程（需要 pandas）
pd = pytest.importorskip("pandas")
from fpf.cleaning import SELECT_MAP  # noqa: E402
from fpf.pipeline import run_pipeline  # noqa: E402

VARIANT = {   # 标准列名 → 平台改过的写法
    "分娩信息_分娩窝重（kg）": "分娩信息_分娩窝重(kg)",
    "后备信息_首配日龄": "后备信息_首配日龄（天）",
    "分娩信息_活仔": "分娩信息_活仔数",
    "配种信息_配种背膘": "配种信息_配种背膘 (mm)",
}


def _sow_rows(n=6, month=1):
    rows = []
    for i in range(n):
        r = {}
        for _, src in SELECT_MAP:
            if "日期" in src:
                r[src] = datetime.datetime(2026, month, 1 + i)
            elif any(k in src for k in ("胎次", "日龄", "仔", "死胎", "木乃伊", "头数", "间距", "天数", "总产")):
                r[src] = 5 + i
            elif any(k in src for k in ("体重", "窝重", "背膘", "总重")):
                r[src] = 12.5 + i
            else:
                r[src] = f"{src[-2:]}{i}"
        r["猪场"] = "金沙一场"
        r["品种"] = "长白"
        r["品系"] = "S332"
        r["国标编码"] = f"CN{month:02d}{i:04d}"
        rows.append(r)
    return rows


def _write(path, header, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(header)
    for r in rows:
        ws.append([r.get(h) for h in header])
    wb.save(path)


def _std_header():
    return [src for _, src in SELECT_MAP]


def test_variant_headers_give_same_result(tmp_path):
    rows = _sow_rows()
    a, b = tmp_path / "a", tmp_path / "b"
    a.mkdir()
    b.mkdir()
    _write(str(a / "标准.xlsx"), _std_header(), rows)
    hdr = [VARIANT.get(h, h) for h in _std_header()]
    hdr = hdr[::-1] + ["新增列1", "新增列2"]                          # 顺序反过来、多两列
    vrows = [{VARIANT.get(k, k): v for k, v in r.items()} for r in rows]
    _write(str(b / "变体.xlsx"), hdr, vrows)
    std, _ = run_pipeline([str(a)], task="sow", log=lambda s: None, baseline=False)
    var, _ = run_pipeline([str(b)], task="sow", log=lambda s: None, baseline=False)
    pd.testing.assert_frame_equal(std.reset_index(drop=True), var.reset_index(drop=True))


def test_missing_required_lists_candidates(tmp_path):
    hdr = ["猪场_名称" if h == "猪场" else h for h in _std_header()]
    _write(str(tmp_path / "x.xlsx"), hdr, [{("猪场_名称" if k == "猪场" else k): v for k, v in r.items()}
                                          for r in _sow_rows()])
    with pytest.raises(ValueError) as e:
        run_pipeline([str(tmp_path / "x.xlsx")], task="sow", log=lambda s: None, baseline=False)
    assert "猪场" in str(e.value)


def test_missing_optional_is_empty(tmp_path):
    drop = "离场信息_离场原因"
    hdr = [h for h in _std_header() if h != drop]
    _write(str(tmp_path / "x.xlsx"), hdr, _sow_rows())
    lines = []
    df, _ = run_pipeline([str(tmp_path / "x.xlsx")], task="sow", log=lines.append, baseline=False)
    assert df["离场原因"].isna().all()


def test_merge_months_alert_raw_and_change_log(tmp_path):
    src = tmp_path / "下载"
    src.mkdir()
    _write(str(src / "2026-01.xlsx"), _std_header(), _sow_rows(4, 1))
    hdr = [VARIANT.get(h, h) for h in _std_header()] + ["新增列"]
    _write(str(src / "2026-02.xlsx"), hdr, [{VARIANT.get(k, k): v for k, v in r.items()} for r in _sow_rows(5, 2)])
    out = str(tmp_path / "结果" / "母猪.rds")
    df, written = run_pipeline([str(src)], task="sow", out_path=out, log=lambda s: None)
    assert len(df) == 9
    assert df.attrs["schema_alerts"] and "2026-01.xlsx" in df.attrs["schema_alerts"][0]
    raw_path = str(tmp_path / "结果" / "母猪_完整合并.rds")
    assert os.path.getsize(raw_path) > 100
    with open(str(tmp_path / "结果" / "母猪_列变化记录.csv"), encoding="utf-8-sig") as f:
        rec = list(csv.reader(f))
    kinds = {r[1] for r in rec[1:]}
    assert "按同一列合并" in kinds and "缺少的列" in kinds
    # 列对齐了：改名的列没有拆成两列
    assert not any("活仔数" in c for c in df.columns)


def test_full_merged_data_keeps_all_columns(tmp_path):
    src = tmp_path / "下载"
    src.mkdir()
    rows = _sow_rows(4)
    rows.append(dict(rows[0]))                                      # 一条完全重复的记录：处理时会删掉
    for k, r in enumerate(rows):
        r["额外列"] = f"e{k}"
        r["猪场类型"] = "原始的值"                                    # 和处理后新增的列同名
    _write(str(src / "m.xlsx"), _std_header() + ["额外列", "猪场类型"], rows)
    df, written = run_pipeline([str(src)], task="sow", out_path=str(tmp_path / "x.csv"), fmt="csv",
                               log=lambda s: None, baseline=False)
    full = pd.read_csv(str(tmp_path / "x_完整合并.csv"), encoding="utf-8-sig")
    assert len(full) == len(df) == 4                                # 行和处理结果相同
    assert list(full.columns[:df.shape[1]]) == list(df.columns)     # 处理过的列在前、列名相同
    assert list(full["额外列"]) == ["e0", "e1", "e2", "e3"]          # 没选用的列接在后面，行对得上
    assert "猪场类型_原始" in full.columns and "配种信息_配种日期" not in full.columns
    main = pd.read_csv(written, encoding="utf-8-sig")
    assert "额外列" not in main.columns                              # 处理结果本身不变


def test_baseline_alert_between_runs(tmp_path):
    src = tmp_path / "a"
    src.mkdir()
    _write(str(src / "m.xlsx"), _std_header(), _sow_rows(3))
    run_pipeline([str(src)], task="sow", log=lambda s: None)
    src2 = tmp_path / "b"
    src2.mkdir()
    _write(str(src2 / "m.xlsx"), _std_header() + ["平台新增列"], _sow_rows(3))
    df, _ = run_pipeline([str(src2)], task="sow", log=lambda s: None)
    assert any("上次处理" in a and "平台新增列" in a for a in df.attrs["schema_alerts"])


def test_transfer_required_alias(tmp_path):
    d = tmp_path / "t"
    d.mkdir()
    _write(str(d / "ZY1_调拨_汽运_甲场-乙场_后备母猪_2头_20260105.xlsx"), ["耳号", "品种/品系"],
           [{"耳号": "A", "品种/品系": "S332"}, {"耳号": "B", "品种/品系": "托美"}])
    df, _ = run_pipeline([str(d)], task="transfer", log=lambda s: None, baseline=False)
    assert len(df) == 2


# --------------------------------------------------------------------------- 下载器的分段合并
def test_downloader_merge_aligns_by_name(tmp_path):
    import task_genetic as gn
    a, b = str(tmp_path / "a.xlsx"), str(tmp_path / "b.xlsx")
    _write(a, ["序号", "国标编码", "体重（kg）", "场"], [{"序号": 1, "国标编码": "X1", "体重（kg）": 100, "场": "甲"}])
    _write(b, ["序号", "场", "国标编码", "体重(kg)", "新列"],
           [{"序号": 1, "场": "乙", "国标编码": "X2", "体重(kg)": 110, "新列": "n"}])
    out = str(tmp_path / "m.xlsx")
    assert gn.merge_xlsx([a, b], out) == 2
    ws = openpyxl.load_workbook(out).active
    rows = [[c.value for c in r] for r in ws.iter_rows()]
    assert rows[0] == ["序号", "国标编码", "体重（kg）", "场", "新列"]
    assert rows[1] == [1, "X1", 100, "甲", None]
    assert rows[2] == [2, "X2", 110, "乙", "n"]
