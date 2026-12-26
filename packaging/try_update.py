# -*- coding: utf-8 -*-
"""用一份打包好的程序试小更新（GitHub Actions 里运行）：
坏的版本装不上、好的版本装得上、正在用的版本坏了 exe 会退回上一个版本。

    python packaging/try_update.py 程序文件夹的副本 yingzi-downloader-update.zip
"""

import hashlib
import json
import os
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

EXE = "影子科技数据下载器"


def variant(package, version, changes):
    """同一个更新包，换一个版本号，替换几个文件（替换的文件去掉编译好的 .pyc，按源码运行）。"""
    changes = {"yz_version.py": f'__version__ = "{version}"\n'.encode(), **changes}
    stems = {Path(name).stem for name in changes}
    with zipfile.ZipFile(package) as z:
        manifest = json.loads(z.read("manifest.json"))
        files = {n: z.read(n) for n in manifest["files"]
                 if not (n.startswith("__pycache__/") and n.split("/")[1].split(".")[0] in stems)}
    files.update(changes)
    manifest.update(version=version, files={n: hashlib.sha256(d).hexdigest() for n, d in files.items()})
    target = Path(package).with_name(f"update-{version}.zip")
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("manifest.json", json.dumps(manifest))
        for n, d in files.items():
            z.writestr(n, d)
    return target


def main(program, package):
    exe = next(p for p in program.iterdir() if p.is_file() and p.stem == EXE)
    current = program / "app" / "current.txt"
    first = current.read_text(encoding="utf-8")
    out = Path(tempfile.mkdtemp())
    log = program / "更新记录.log"

    def run(*args):
        return subprocess.run([str(exe), *map(str, args)], timeout=300).returncode

    def report():
        return (out / "selftest.txt").read_text(encoding="utf-8")

    try:
        broken = variant(package, "98.0.0", {"app_gui.py": b"import nothing_like_this\n"})
        begin = time.monotonic()
        assert run("--update", broken) == 1, "坏的版本被装上了"
        assert time.monotonic() - begin < 120, "坏的版本弹出错误框等人点"
        assert current.read_text(encoding="utf-8") == first
        assert run("--update", variant(package, "99.0.0", {})) == 0, "更新没有装上"
        assert current.read_text(encoding="utf-8") == "99.0.0"
        assert run("--selftest", "--out", out) == 0
        assert "影子科技数据下载器 99.0.0" in report(), report()
        # 正在用的版本坏了：exe 退回上一个版本
        for p in (program / "app" / "99.0.0").rglob("app_gui*"):
            p.unlink()
        assert run("--selftest", "--out", out) == 0
        assert f"影子科技数据下载器 {first}" in report(), report()
    finally:
        if log.exists():
            print(log.read_text(encoding="utf-8").encode("ascii", "backslashreplace").decode())
    print("小更新测试：通过")


if __name__ == "__main__":
    main(Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve())
