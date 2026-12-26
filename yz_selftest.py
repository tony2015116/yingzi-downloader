# -*- coding: utf-8 -*-
"""
自检：影子科技数据下载器.exe --selftest --out 文件夹
================================================================
检查打包好的程序能否正常工作，结果写到 <文件夹>\\selftest.txt，全部通过返回 0。
GitHub Actions 打包后运行它；小更新安装前也用它试启动新版本（yz_update._starts）。
每行以 OK / WARN / ERROR 开头；只有 ERROR 算失败。
"""

import os
import platform
import sys
import tempfile
import traceback


def run(out):
    from yz_version import __version__
    lines = [f"影子科技数据下载器 {__version__}", f"Python {platform.python_version()} {platform.machine()}"]
    failed = []

    def step(name, fn, warn_only=False):
        try:
            info = fn()
            lines.append(f"OK {name}" + (f"：{info}" if info else ""))
        except Exception as e:
            lines.append(f"{'WARN' if warn_only else 'ERROR'} {name}：{type(e).__name__}: {str(e)[:300]}")
            if not warn_only:
                failed.append(name)
                lines.append("    " + traceback.format_exc().strip().replace("\n", "\n    "))

    def imports():
        import yz_core, yz_xlsx, yz_update, schedule_plan  # noqa: F401
        import task_report, task_transfer, task_sowfile, task_genetic, task_ebv, task_pedigree  # noqa: F401
        import openpyxl, xlrd  # noqa: F401
        from selenium.webdriver.chrome.webdriver import WebDriver  # noqa: F401
        from selenium.webdriver.edge.webdriver import WebDriver as E  # noqa: F401
        return ""

    def runtime():
        import yz_update
        if not getattr(sys, "frozen", False):
            return "源码运行"
        return f"运行环境 {yz_update.runtime()}，代码 {os.path.dirname(os.path.abspath(__file__))}"

    def selenium_manager():
        from selenium.webdriver.common.selenium_manager import SeleniumManager
        path = SeleniumManager()._get_binary()
        if not os.path.exists(path):
            raise FileNotFoundError(path)
        return os.path.basename(str(path))

    def webdriver_js():
        # Selenium 读取元素属性、判断是否可见用的脚本文件，打包时漏掉会在运行中才出错
        import importlib.resources as ir
        for name in ("getAttribute.js", "isDisplayed.js"):
            if not (ir.files("selenium.webdriver.remote") / name).is_file():
                raise FileNotFoundError(name)
        return ""

    def excel():
        import openpyxl
        import yz_xlsx
        d = tempfile.mkdtemp()
        p = os.path.join(d, "t.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["序号", "耳号", "场"])
        for i in range(1, 51):
            ws.append([i, f"CN{i:04d}", "测试场"])
        wb.save(p)
        if yz_xlsx.data_rows(p) != 50:
            raise AssertionError("行数不对")
        yz_xlsx.append_columns(p, ["场2"], ["甲"], list(range(2, 52)), widths=[12],
                               info_sheet=("下载信息", [("项目", "内容")], {"A": 16}))
        wb = openpyxl.load_workbook(p)
        if wb.worksheets[0]["D51"].value != "甲" or wb.sheetnames[-1] != "下载信息":
            raise AssertionError("追加列不对")
        return ""

    def browser():
        import yz_core as core
        found = [p for p in core.CHROME_CANDIDATES + core.EDGE_CANDIDATES if p and os.path.exists(p)]
        if not found:
            raise FileNotFoundError("没有找到 Chrome 或 Edge")
        return found[0]

    def writable():
        base = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else os.getcwd()
        p = os.path.join(base, ".写入测试")
        with open(p, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(p)
        return base

    def window():
        import tkinter as tk
        import app_gui
        root = tk.Tk()
        app = app_gui.App(root, selftest=True)
        root.update()
        title = root.title()
        icon = app_gui.set_icon(root)
        root.destroy()
        if not icon:
            raise RuntimeError("窗口图标文件缺失或无法读取")
        return f"{title}，{len(app_gui.KINDS)} 个功能，有图标"

    step("导入程序模块", imports)
    step("运行环境", runtime)
    step("Selenium Manager", selenium_manager)
    step("Selenium 脚本文件", webdriver_js)
    step("Excel 读写", excel)
    step("浏览器", browser, warn_only=True)
    step("程序目录可写入", writable, warn_only=True)
    step("窗口", window)
    lines.append("结果：" + ("全部通过" if not failed else "失败 " + "、".join(failed)))
    os.makedirs(out, exist_ok=True)
    with open(os.path.join(out, "selftest.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return 1 if failed else 0
