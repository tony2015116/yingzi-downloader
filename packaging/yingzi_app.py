# -*- coding: utf-8 -*-
"""exe 的入口（属于运行环境，小更新不会改它）。

只负责选版本：app\\current.txt 写的版本优先，其次按版本号从新到旧；只用和本运行环境匹配的版本
（app\\<版本>\\manifest.json 的 runtime）。一个版本打不开就换下一个，并记到「更新记录.log」。
选好后调用 app_gui.main()：没有参数时打开窗口；--run-schedule、--selftest、--update 等由它处理。
它必须能配合以后所有版本工作，所以这里尽量少写东西。
"""

import datetime
import json
import os
import sys
import traceback
from pathlib import Path

APP_ENV = "YINGZI_APP"


def note(text):
    try:
        with open(Path(sys.executable).parent / "更新记录.log", "a", encoding="utf-8") as f:
            f.write(f"[{datetime.datetime.now():%Y-%m-%d %H:%M:%S}] {text}\n")
    except OSError:
        pass


def app_folders(root):
    one = os.environ.get(APP_ENV)
    if one:                                  # 安装更新前试启动新版本
        return [Path(one)]
    runtime = (Path(sys._MEIPASS) / "runtime.txt").read_text(encoding="utf-8").strip()
    found = {}
    try:
        folders = list(root.iterdir())
    except OSError:
        folders = []
    for folder in folders:
        try:
            manifest = json.loads((folder / "manifest.json").read_text(encoding="utf-8"))
            if manifest["runtime"] == runtime:
                found[folder.name] = tuple(int(n) for n in manifest["version"].split("."))
        except (OSError, ValueError, KeyError, AttributeError):
            continue
    names = sorted(found, key=found.get, reverse=True)
    try:
        current = (root / "current.txt").read_text(encoding="utf-8").strip()
    except OSError:
        current = ""
    names.sort(key=lambda name: name != current)
    return [root / name for name in names]


def load_main():
    error = None
    for folder in app_folders(Path(sys.executable).parent / "app"):
        sys.path.insert(0, str(folder))
        try:
            import app_gui
            return app_gui.main
        except Exception as problem:         # 不管是什么问题，旧一点的版本也许能用
            error = problem
            note(f"{folder.name} 打不开，换用另一个版本：\n{traceback.format_exc()}")
            sys.path.remove(str(folder))
            for name, module in list(sys.modules.items()):
                f = getattr(module, "__file__", None) or ""
                if f and Path(f).resolve().is_relative_to(folder.resolve()):
                    del sys.modules[name]
    raise SystemExit(f"app 文件夹里没有能用的版本，请重新安装完整的程序。{error or ''}")


def start():
    if "--multiprocessing-fork" in sys.argv:  # 数据处理「并行读取」开的子进程：先找到程序代码，再交给 multiprocessing
        import multiprocessing
        folders = app_folders(Path(sys.executable).parent / "app")
        if folders:
            sys.path.insert(0, str(folders[0]))
        multiprocessing.freeze_support()
        return 0
    if not os.environ.get(APP_ENV):
        return load_main()()
    # 试启动新版本：没有控制台的程序出错会弹框等人点，这里没人看，错误写进日志
    try:
        return load_main()()
    except BaseException:
        note(f"新版本没能启动：\n{traceback.format_exc()}")
        return 1


if __name__ == "__main__":
    sys.exit(start())
