# -*- coding: utf-8 -*-
"""用户数据放在安装目录之外：卸载重装不丢；以前放在程序文件夹里的自动搬过去。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_core as core  # noqa: E402


def test_migrate_from_app_dir(tmp_path, monkeypatch):
    app, data = tmp_path / "安装目录", tmp_path / "数据"
    (app / "browser_profile" / "chrome").mkdir(parents=True)
    (app / "browser_profile" / "chrome" / "Cookies").write_text("x")
    (app / "影子科技下载器设置.json").write_text('{"accounts": [{"user": "a"}]}', encoding="utf-8")
    (app / ".env").write_text("YINGZI_USER=a\n", encoding="utf-8")
    monkeypatch.setattr(core, "_app_dir", lambda: str(app))
    monkeypatch.setenv(core.DATA_ENV, str(data))
    moved = core.migrate_user_data()
    assert set(moved) == {"影子科技下载器设置.json", ".env", "browser_profile"}
    assert (data / "影子科技下载器设置.json").read_text(encoding="utf-8").startswith('{"accounts"')
    assert (app / "影子科技下载器设置.json").exists()            # 设置是复制，原文件留着
    assert (data / "browser_profile" / "chrome" / "Cookies").exists() and not (app / "browser_profile").exists()
    assert core._env_path() == str(data / ".env")
    assert core._profile_root() == str(data / "browser_profile")
    # 再运行一次：已有的不覆盖
    (app / "影子科技下载器设置.json").write_text("{}", encoding="utf-8")
    assert core.migrate_user_data() == []
    assert "accounts" in (data / "影子科技下载器设置.json").read_text(encoding="utf-8")


def test_same_dir_no_migration(tmp_path, monkeypatch):
    monkeypatch.setattr(core, "_app_dir", lambda: str(tmp_path))
    monkeypatch.setenv(core.DATA_ENV, str(tmp_path))
    assert core.migrate_user_data() == []
