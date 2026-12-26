# -*- coding: utf-8 -*-
"""小更新：能装的装上，不能装的拒绝，正在用的版本始终不变。"""

import hashlib
import json
import os
import sys
import zipfile

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import yz_update as update  # noqa: E402
from yz_version import __version__  # noqa: E402


def package(path, version="99.1.0", runtime="r1", files=None, spoil=None, extra=None, name="yingzi-downloader"):
    files = files or {"app_gui.py": b"x = 1\n", "__pycache__/app_gui.cpython-312.pyc": b"\0\1"}
    manifest = {"name": name, "version": version, "runtime": runtime,
                "files": {n: hashlib.sha256(d).hexdigest() for n, d in files.items()}}
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("manifest.json", json.dumps(manifest))
        for n, d in {**files, **(extra or {})}.items():
            z.writestr(n, b"changed" if n == spoil else d)
    return path


@pytest.fixture
def root(tmp_path):
    root = tmp_path / "app"
    for v in ("0.0.1", "0.0.2", __version__):
        (root / v).mkdir(parents=True)
    (root / "current.txt").write_text(__version__, encoding="utf-8")
    return root


def names(root):
    return sorted(p.name for p in root.iterdir())


def test_install(root, tmp_path):
    started = []
    v = update.install(package(tmp_path / "u.zip"), root, "r1", starts=lambda f: started.append(f) or "")
    assert v == "99.1.0" == update.current_version(root)
    assert (root / "99.1.0" / "app_gui.py").read_bytes() == b"x = 1\n"
    assert started and names(root) == sorted([__version__, "99.1.0", "current.txt"])   # 留一个可以退回的版本
    with pytest.raises(update.UpdateError, match="重新打开"):
        update.install(tmp_path / "u.zip", root, "r1", starts=lambda f: "")


@pytest.mark.parametrize("options, message", [
    ({"runtime": "r2"}, "完整的程序"), ({"version": "0.0.3"}, "不用更新"), ({"version": __version__}, "不用更新"),
    ({"spoil": "app_gui.py"}, "已损坏"), ({"extra": {"other.py": b""}}, "清单不一致"),
    ({"files": {"../../evil.py": b""}}, "不正常的文件名"), ({"files": {"C:/evil.py": b""}}, "不正常的文件名"),
    ({"version": "../9"}, "版本号"), ({"name": "tidyppt-station"}, "更新包"),
])
def test_refused(root, tmp_path, options, message):
    before = names(root)
    with pytest.raises(update.UpdateError, match=message):
        update.install(package(tmp_path / "u.zip", **options), root, "r1", starts=lambda f: "")
    assert names(root) == before and update.current_version(root) == __version__


def test_not_a_package(root, tmp_path):
    (tmp_path / "half.zip").write_bytes(package(tmp_path / "u.zip").read_bytes()[:200])
    with zipfile.ZipFile(tmp_path / "other.zip", "w") as z:
        z.writestr("a.txt", "a")
    for name in ("half.zip", "other.zip"):
        with pytest.raises(update.UpdateError):
            update.install(tmp_path / name, root, "r1", starts=lambda f: "")


def test_a_version_that_does_not_start_is_not_used(root, tmp_path):
    before = names(root)
    with pytest.raises(update.UpdateError, match="没能启动.*ERROR x"):
        update.install(package(tmp_path / "u.zip"), root, "r1", starts=lambda f: "ERROR x")
    assert names(root) == before and update.current_version(root) == __version__


def test_versions():
    assert update.numbers("1.10.0") > update.numbers("1.9.3")
    with pytest.raises(update.UpdateError):
        update.numbers("v1.0")
