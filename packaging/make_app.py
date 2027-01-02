# -*- coding: utf-8 -*-
"""把程序代码放进 PyInstaller 做好的文件夹，并打出小更新包。

    python packaging/make_app.py [dist/yingzi-downloader]

    <文件夹>/app/<版本>/manifest.json      版本、运行环境、每个文件的 SHA-256
    <文件夹>/app/<版本>/*.py + __pycache__  程序代码（预先编译好：exe 不写 __pycache__，否则每次启动都要编译）
    <文件夹>/app/current.txt               启动哪个版本
    yingzi-downloader-update.zip           app/<版本> 的内容（小更新包）
"""

import compileall
import hashlib
import json
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path
from py_compile import PycInvalidationMode

ROOT = Path(__file__).resolve().parent.parent
# 程序代码：不打进运行环境，放在 app/<版本>/ 里，小更新只换这些
APP_MODULES = ["app_gui", "yz_core", "yz_xlsx", "yz_update", "yz_selftest", "yz_version", "yz_theme", "yz_clock", "schedule_plan",
               "ui_icons", "task_report", "task_transfer", "task_sowfile", "task_genetic", "task_ebv",
               "task_pedigree", "combo_gilt", "app_fpf", "fpf_cli", "fpf"]   # fpf 是文件夹（数据处理）
NAME = "yingzi-downloader"
EXE_NAME = "FPF数据助手"
UPDATE_ZIP = "yingzi-downloader-update.zip"
# 程序代码旁边的其他文件（窗口图标）：跟着小更新包走
APP_FILES = ["icon.ico", "icon.png"]


def version():
    text = (ROOT / "yz_version.py").read_text(encoding="utf-8")
    return re.search(r'__version__\s*=\s*"([^"]+)"', text).group(1)


VERSION_TEMPLATE = """# UTF-8
VSVersionInfo(
  ffi=FixedFileInfo(filevers={t}, prodvers={t}, mask=0x3f, flags=0x0, OS=0x40004,
                    fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('080404b0', [
      StringStruct('CompanyName', 'tony2015116'),
      StringStruct('FileDescription', '{name}'),
      StringStruct('FileVersion', '{v}'),
      StringStruct('InternalName', 'yingzi-downloader'),
      StringStruct('LegalCopyright', 'tony2015116'),
      StringStruct('OriginalFilename', '{name}.exe'),
      StringStruct('ProductName', '{name}'),
      StringStruct('ProductVersion', '{v}')])]),
    VarFileInfo([VarStruct('Translation', [2052, 1200])])
  ]
)
"""


def write_version_file(path):
    """exe 的版本信息（文件属性 → 详细信息）。没有版本信息的 exe 更容易被杀毒软件当成可疑程序。"""
    v = version()
    nums = [int(x) for x in re.findall(r"\d+", v)][:4]
    nums += [0] * (4 - len(nums))
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    Path(path).write_text(VERSION_TEMPLATE.format(t=tuple(nums), v=v, name=EXE_NAME), encoding="utf-8")
    return str(path)


def make_app(dist, update):
    dist, update = Path(dist), Path(update)
    v = version()
    app = dist / "app"
    folder = app / v
    shutil.rmtree(app, ignore_errors=True)
    folder.mkdir(parents=True)
    for m in APP_MODULES:
        if (ROOT / m).is_dir():                     # 包（文件夹）：只要 .py
            (folder / m).mkdir()
            for p in sorted((ROOT / m).glob("*.py")):
                shutil.copy2(p, folder / m / p.name)
        else:
            shutil.copy2(ROOT / f"{m}.py", folder / f"{m}.py")
    for name in APP_FILES:
        shutil.copy2(ROOT / name, folder / name)
    if not compileall.compile_dir(folder, quiet=1, stripdir=str(folder), legacy=False,
                                  invalidation_mode=PycInvalidationMode.UNCHECKED_HASH):
        raise SystemExit("编译失败")
    files = {p.relative_to(folder).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest()
             for p in sorted(folder.rglob("*")) if p.is_file()}
    runtime = next(dist.glob("**/runtime.txt")).read_text(encoding="utf-8").strip()
    manifest = {"name": NAME, "version": v, "runtime": runtime, "files": files}
    (folder / "manifest.json").write_text(json.dumps(manifest, indent=1, ensure_ascii=False), encoding="utf-8")
    (app / "current.txt").write_text(v, encoding="utf-8")
    with zipfile.ZipFile(update, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for name in ("manifest.json", *files):
            z.write(folder / name, name)
    return folder


if __name__ == "__main__":
    out = make_app(sys.argv[1] if len(sys.argv) > 1 else ROOT / "dist" / NAME, ROOT / UPDATE_ZIP)
    print(out, f"{os.path.getsize(ROOT / UPDATE_ZIP) / 1024:.0f} KB")
