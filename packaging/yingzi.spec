# -*- mode: python ; coding: utf-8 -*-
# PyInstaller：pyinstaller --noconfirm packaging/yingzi.spec（在仓库根目录，先 pip install -c packaging/versions.txt -r requirements.txt）
# 然后 python packaging/make_app.py 把程序代码放进 app/<版本>/。
# 文件夹版（不是单个 exe）：启动时不用先解压 1000 多个文件，杀毒软件也不用每次重新扫描。
# 不打包浏览器和驱动：用电脑上装好的 Chrome / Edge。
import hashlib
import platform
import sys
from importlib.metadata import version
from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

here = Path(SPECPATH)
root = here.parent
sys.path.insert(0, str(here))
from make_app import APP_MODULES, EXE_NAME, NAME, write_version_file  # noqa: E402

# 标准库也全部带上：以后的版本多用到一个标准库模块时，小更新包照样能用
UNUSED = {"antigravity", "ensurepip", "idlelib", "lib2to3", "pydoc_data", "test", "this", "turtle", "turtledemo",
          "venv", "tkinter.test"}
import importlib.util  # noqa: E402
standard = [n for n in sorted(sys.stdlib_module_names)
            if not n.startswith("_") and n not in UNUSED and importlib.util.find_spec(n) is not None]

# Selenium 的数据文件：只要本平台（Windows）的 selenium-manager 和运行时要读的 .js / .json；
# 不要别的平台的 selenium-manager（macOS + Linux 共 9 MB），不要各版本 devtools 的源码。
if sys.platform == "win32":
    KEEP = "windows"
elif sys.platform == "darwin":
    KEEP = "macos"
else:
    KEEP = "linux-arm64" if platform.machine().lower() in ("aarch64", "arm64") else "linux-x86_64"


def other_manager(name):
    name = name.replace("\\", "/")
    return "selenium-manager" in name and f"/{KEEP}/" not in name + "/" and not name.endswith(".cdx.json") \
        or name.endswith(".cdx.json")


selenium_datas = [d for d in collect_data_files("selenium")
                  if not other_manager(d[0]) and "devtools" not in d[0].replace("\\", "/")]

a = Analysis(
    [str(here / "yingzi_app.py")],
    pathex=[str(root)],
    # 程序模块写在这里，是为了让 PyInstaller 找到它们用到的库；模块本身在下面去掉，放到 app/<版本>/ 里
    hiddenimports=[*APP_MODULES, *standard, *collect_submodules("selenium.webdriver.chrome"),
                   *collect_submodules("selenium.webdriver.edge"), *collect_submodules("selenium.webdriver.chromium"),
                   *collect_submodules("webdriver_manager"), "openpyxl", "openpyxl.cell._writer", "xlrd",
                   # 数据处理（fpf）用到的库：pandas / numpy / calamine
                   *[f"fpf.{p.stem}" for p in sorted((root / "fpf").glob("*.py")) if p.stem != "__init__"],
                   "python_calamine", "pandas", "numpy"],
    datas=selenium_datas,
    # 体积：不要测试代码、画图、Fortran 编译工具等用不到的部分
    excludes=["IPython", "jupyter", "notebook", "pytest", "matplotlib", "scipy", "PIL", "jinja2", "pyarrow",
              "numexpr", "bottleneck", "sqlalchemy", "openpyxl.tests", "pandas.tests", "pandas.plotting._matplotlib",
              "numpy.tests", "numpy.f2py", "numpy.distutils", "numpy.testing.tests", "numpy._pyinstaller",
              "PyQt5", "PyQt6", "PySide2", "PySide6", *UNUSED],
    noarchive=True,          # 单个文件：安装程序压缩得比 PyInstaller 更好
)
for toc in (a.pure, a.datas):
    toc[:] = [e for e in toc if e[0].replace("\\", "/").split("/")[0].split(".")[0] not in APP_MODULES]
# collect_data_files 之外，钩子也可能带进别的平台的 selenium-manager
for toc in (a.datas, a.binaries):
    toc[:] = [e for e in toc if not other_manager(e[0]) and "/devtools/" not in e[0].replace("\\", "/")]

# 运行环境的指纹：库和 Python 一样，小更新包才能装
parts = sorted(e[0].replace("\\", "/") for toc in (a.pure, a.datas, a.binaries) for e in toc)
parts += [f"{n} {version(n)}" for n in ("selenium", "webdriver-manager", "openpyxl", "xlrd", "pyinstaller")]
parts += [platform.python_version(), (here / "yingzi_app.py").read_text(encoding="utf-8")]
runtime = Path(workpath) / "runtime.txt"
runtime.write_text(hashlib.sha256("\n".join(parts).encode("utf-8")).hexdigest()[:16], encoding="utf-8")
a.datas.append(("runtime.txt", str(runtime), "DATA"))

icon = root / "icon.ico"
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True,
    name=EXE_NAME,           # FPF数据助手.exe；安装程序会删掉改名前的 影子科技数据下载器.exe 并更新计划任务
    console=False,
    upx=False,               # UPX 压缩过的 exe 更容易被误报
    version=write_version_file(Path(workpath) / "version_info.txt"),
    icon=str(icon) if icon.exists() else None,
)
coll = COLLECT(exe, a.binaries, a.datas, name=NAME, upx=False)
