# -*- coding: utf-8 -*-
"""系谱查询出错重试：接着上次的进度查，已经查过的批次、已经找到的编码不再重查。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import task_pedigree as tp  # noqa: E402


def test_retry_resumes(tmp_path, monkeypatch):
    monkeypatch.setitem(tp.CONFIG, "DOWNLOAD_DIR", str(tmp_path))
    monkeypatch.setitem(tp.CONFIG, "CODE_BATCH", 2)
    codes = [f"YYGXYXS2400650{i}" for i in range(1, 6)]
    A1, A3, A4 = codes[0], codes[2], codes[3]
    farm_has = {"F1": {A1}, "F2": {A3, A4}}
    calls, boom = [], {"left": 1}

    def fake_export(driver, farm, status, batch):
        calls.append((farm, status, tuple(batch)))
        if farm == "F2" and boom["left"]:          # 第二个场查到一半出错（如弹窗卡住）
            boom["left"] -= 1
            raise RuntimeError("点「确定」后批量输入弹窗没有关闭")
        hit = [c for c in batch if c in farm_has.get(farm, set())]
        if not hit:
            return None
        p = tmp_path / f"tmp_{len(calls)}.xlsx"
        p.write_text(",".join(hit))
        return str(p), len(hit), len(hit)

    monkeypatch.setattr(tp, "export_once", fake_export)
    monkeypatch.setattr(tp, "found_codes", lambda p: set(open(p).read().split(",")))
    monkeypatch.setattr(tp, "merge_with_source", lambda pieces, out: (open(out, "w").close(), 3)[1])
    monkeypatch.setattr(tp, "write_record", lambda *a, **k: None)
    task = {"codes": codes, "farms": ["F1", "F2"], "status": "只查在场"}
    tp._RESUME.clear()
    try:
        tp.download_task(None, task)
        raise AssertionError("应当出错")
    except RuntimeError:
        pass
    first = list(calls)
    calls.clear()
    res = tp.download_task(None, task)               # 重试
    assert res["found"] == 3
    # F1 三批（2 + 2 + 1 个）已查完，重试时不再查 F1
    assert all(c[0] == "F2" for c in calls), calls
    assert len([c for c in first if c[0] == "F1"]) == 3
    assert not tp._RESUME                            # 成功后清掉进度
    # 同一个文件夹，F1 导出的文件还在
    files = os.listdir(res["path"] if os.path.isdir(res["path"]) else os.path.dirname(res["path"]))
    assert any("F1" in f for f in files)
