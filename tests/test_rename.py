# -*- coding: utf-8 -*-
"""改名为 FPF数据助手：数据文件夹、设置 / 日志文件、Windows 计划任务名自动迁移。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_core as core  # noqa: E402
import schedule_plan as sp  # noqa: E402


def test_data_folder_renamed(tmp_path, monkeypatch):
    monkeypatch.setattr(sys, "argv", ["x"])
    monkeypatch.delenv("YINGZI_APP", raising=False)
    old = tmp_path / "影子科技数据下载器"
    (old / "browser_profile").mkdir(parents=True)
    (old / "影子科技下载器设置.json").write_text("{}", encoding="utf-8")
    d = core._renamed_dir(str(tmp_path))
    assert d == str(tmp_path / "FPF数据助手") and not old.exists()
    assert (tmp_path / "FPF数据助手" / "browser_profile").is_dir()
    p = core.renamed_file(d, core.SETTINGS_NAME, core.OLD_SETTINGS_NAME)
    assert os.path.basename(p) == "FPF数据助手设置.json" and os.path.isfile(p)
    assert core._renamed_dir(str(tmp_path)) == d                 # 第二次：已是新名字


def test_trial_start_keeps_old_folder(tmp_path, monkeypatch):
    monkeypatch.setattr(sys, "argv", ["x", "--selftest"])
    (tmp_path / "影子科技数据下载器").mkdir()
    assert core._renamed_dir(str(tmp_path)).endswith("影子科技数据下载器")
    assert not (tmp_path / "FPF数据助手").exists()


def test_new_install_uses_new_name(tmp_path, monkeypatch):
    monkeypatch.setattr(sys, "argv", ["x"])
    assert core._renamed_dir(str(tmp_path)).endswith("FPF数据助手")


def test_register_deletes_old_task(monkeypatch):
    calls = []

    def fake_run(args):
        calls.append(args)
        if "/Query" in args:
            return True, ""
        return True, ""
    monkeypatch.setattr(sp, "_run", fake_run)
    sched = {"mode": "windows", "freq": "daily", "time": "07:30", "templates": [{"kind": "sow"}]}
    assert sp.register_windows_task(sched)[0]
    assert calls[0][calls[0].index("/TN") + 1] == "FPF数据助手_定时下载"
    assert ["schtasks", "/Delete", "/F", "/TN", "影子科技数据下载器_定时下载"] in calls
