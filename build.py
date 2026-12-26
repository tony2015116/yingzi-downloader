# -*- coding: utf-8 -*-
"""
本地打包（与 GitHub Actions 的步骤相同）
================================================================
    python build.py              # 打包：dist\\yingzi-downloader\\（文件夹版）+ yingzi-downloader-update.zip
    python build.py --setup      # 再用 Inno Setup 做安装程序 yingzi-downloader-setup.exe（需要装 Inno Setup 6）
    python build.py --no-install # 跳过 pip 安装依赖

步骤：
    1. pip install -c packaging/versions.txt -r requirements.txt   库的版本固定，运行环境才不变
    2. pyinstaller packaging/yingzi.spec                            Python 和库（运行环境）
    3. python packaging/make_app.py                                 程序代码放进 app\\<版本>\\，并打出小更新包
    4. 影子科技数据下载器.exe --selftest                             自检
"""

import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "packaging"))
from make_app import APP_MODULES, EXE_NAME, NAME, version  # noqa: E402


def run(cmd, **kw):
    print(">>", " ".join(map(str, cmd)), flush=True)
    return subprocess.call(cmd, cwd=HERE, **kw)


def main():
    if sys.version_info < (3, 10):
        sys.exit("需要 Python 3.10 或更高版本")
    if "--no-install" not in sys.argv:
        if run([sys.executable, "-m", "pip", "install", "-c", "packaging/versions.txt", "-r", "requirements.txt"]):
            sys.exit("安装依赖失败")
    if run([sys.executable, "-c", "import " + ", ".join(APP_MODULES) + "; print('导入检查通过')"]):
        sys.exit("程序代码导入失败")
    if run([sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "packaging/yingzi.spec"]):
        sys.exit("PyInstaller 打包失败")
    if run([sys.executable, "packaging/make_app.py"]):
        sys.exit("生成 app 文件夹失败")
    dist = os.path.join(HERE, "dist", NAME)
    for name in (".env.example",):
        if os.path.exists(os.path.join(HERE, name)):
            shutil.copy(os.path.join(HERE, name), dist)
    exe = os.path.join(dist, EXE_NAME + (".exe" if os.name == "nt" else ""))
    out = os.path.join(HERE, "build", "selftest")
    code = run([exe, "--selftest", "--out", out])
    try:
        print(open(os.path.join(out, "selftest.txt"), encoding="utf-8").read())
    except OSError:
        pass
    if code:
        sys.exit("自检没有通过")
    if "--setup" in sys.argv:
        iscc = os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), "Inno Setup 6", "ISCC.exe")
        if not os.path.exists(iscc):
            sys.exit(f"没有找到 Inno Setup：{iscc}")
        if run([iscc, "/Q", f"/DVersion={version()}", r"packaging\setup.iss"]):
            sys.exit("安装程序生成失败")
    print(f"完成：{dist}")


if __name__ == "__main__":
    main()
