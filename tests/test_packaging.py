# -*- coding: utf-8 -*-
"""打包清单：程序代码里 import 的本地模块都要列在 packaging/make_app.py 的 APP_MODULES 里，
否则安装版 / 小更新包里缺文件，软件打不开。"""
import ast
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "packaging"))


def test_local_imports_are_packaged():
    from make_app import APP_MODULES
    local = {f[:-3] for f in os.listdir(ROOT) if f.endswith(".py")} | {"fpf"}
    missing = set()
    for m in APP_MODULES:
        path = os.path.join(ROOT, m + ".py")
        if not os.path.exists(path):
            continue
        tree = ast.parse(open(path, encoding="utf-8").read())
        for node in ast.walk(tree):
            names = []
            if isinstance(node, ast.Import):
                names = [a.name.split(".")[0] for a in node.names]
            elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
                names = [node.module.split(".")[0]]
            missing |= {n for n in names if n in local and n not in APP_MODULES}
    assert not missing, f"没列进 APP_MODULES：{sorted(missing)}"
