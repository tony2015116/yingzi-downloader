# -*- coding: utf-8 -*-
"""
数据处理的命令行（来自独立版 FPF 数据处理工具的 main.py，参数和输出不变）。

    影子科技数据下载器.exe --cli 文件或文件夹 ... -o 输出路径 [--task sow|transfer|archive] [选项]
    影子科技数据下载器.exe --judge S332 托美 SYX32      (品种品系判定)
    影子科技数据下载器.exe --fpf-help                    (查看全部选项)
"""
from __future__ import annotations

import argparse
import os
import sys
import traceback

from fpf.app_io import (APP_NAME, APP_VERSION, log_path_for, parse_sheet, report_error,
                        write_log_file)



# ==============================================================================
# 命令行
# ==============================================================================
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="影子科技数据下载器", description=f"{APP_NAME} v{APP_VERSION}")
    p.add_argument("--cli", nargs="+", metavar="PATH", help="xlsx 文件或文件夹(可多个)")
    p.add_argument("--task", default="sow", choices=["sow", "transfer", "archive", "genetic", "ebv", "pedigree"],
                   help="sow=母猪综合查询(默认), transfer=猪只转移, archive=母猪档案; "
                        "genetic=遗传性状 / ebv=育种值 / pedigree=系谱(只合并)")
    p.add_argument("-o", "--out", required=False, help="输出文件路径")
    p.add_argument("-f", "--format", default="rds", choices=["rds", "csv"])
    p.add_argument("--read-only", action="store_true", help="只读取合并, 不处理")
    p.add_argument("--processor", default=None, help=argparse.SUPPRESS)   # 旧版参数, 兼容
    p.add_argument("--skip", default="default", help="跳过的标题行数: 数字或 auto; 默认按任务")
    p.add_argument("--header-rows", default="default", help="标题行数: 数字或 auto; 默认按任务")
    p.add_argument("--header-fill", default="auto", choices=["auto", "right", "none"])
    p.add_argument("--sheet", default=None, help="工作表名或序号, 逗号分隔; 默认全部")
    p.add_argument("--data-type", default="all", choices=["all", "配种", "分娩", "断奶"],
                   help="母猪综合查询: 按哪个日期筛选")
    p.add_argument("--keep-missing-date", action="store_true",
                   help="母猪综合查询: 不删除关键日期缺失的记录")
    p.add_argument("--workers", type=int, default=1, help="并行读取进程数")
    p.add_argument("--on-error", default="warn", choices=["warn", "stop"])
    p.add_argument("--split-type", action="store_true",
                   help="猪只转移按转入 / 转出分别导出(输出名后加 _转入 / _转出)")
    p.add_argument("--no-full", action="store_true",
                   help="不另外导出「完整合并」数据(处理过、不删列); 默认会导出, 文件名加 _完整合并")
    p.add_argument("--judge", nargs="+", metavar="TEXT", help="品种品系判定, 如 --judge S332 托美")
    p.add_argument("--rules", metavar="JSON",
                   help="自定义品种品系规则文件(在界面「品种品系判定」页签中保存/导出); 默认用内置规则")
    return p


def run_cli(args) -> int:
    from fpf.pipeline import run_pipeline
    from fpf.report import ConsoleSink, PlainSink, Reporter, Tee
    from fpf.rules import BreedRules

    file_sink = PlainSink(lambda s: None)
    rep = Reporter(Tee(ConsoleSink(sys.stdout), file_sink))
    log_file = log_path_for(args.out)
    tb = None
    code = 0
    options = ({"data_type": args.data_type, "drop_missing_date": not args.keep_missing_date}
               if args.task == "sow" else {})
    if args.task == "transfer" and args.split_type:
        options["split_by_type"] = True
    process = not (args.read_only or args.processor == "仅读取(不处理)")
    try:
        rules = BreedRules.load(args.rules) if args.rules else None
        run_pipeline(args.cli, task=args.task, process=process, skip=args.skip,
                     header_rows=args.header_rows, header_fill=args.header_fill,
                     sheet=parse_sheet(args.sheet), on_error=args.on_error,
                     workers=args.workers, options=options,
                     out_path=args.out, fmt=args.format, rules=rules, log=rep,
                     full_out=not args.no_full)
    except Exception as e:
        tb = traceback.format_exc()
        report_error(rep, e, log_file)
        code = 1
    write_log_file(log_file, file_sink.lines, tb)
    return code


def run_judge(values, rules_path=None) -> int:
    from fpf.breed import judge, split_inputs
    from fpf.report import text_width
    from fpf.rules import BreedRules, use_rules
    items = [x for v in values for x in split_inputs(v)]
    with use_rules(BreedRules.load(rules_path) if rules_path else None):
        df = judge(items)
    widths = {c: max(text_width(str(c)), *(text_width(str(x)) for x in df[c])) for c in df.columns}
    line = lambda vals: "  ".join(str(v) + " " * (widths[c] - text_width(str(v)))   # noqa: E731
                                  for c, v in zip(df.columns, vals)).rstrip()
    print(line(df.columns))
    for _, r in df.iterrows():
        print(line(r.values))
    return 0


def attach_parent_console():
    """打包后的 exe 是窗口程序, 从 cmd / PowerShell 运行时默认看不到输出。
    这里接回启动它的命令行窗口, 并开启颜色(ANSI)和 UTF-8。"""
    if not (sys.platform.startswith("win") and getattr(sys, "frozen", False)):
        return
    if sys.stdout is not None:   # 输出已重定向到文件 / 管道(如 R system2), 保持不变
        return
    try:
        import ctypes
        import msvcrt
        k32 = ctypes.windll.kernel32
        if not k32.AttachConsole(-1):          # ATTACH_PARENT_PROCESS
            return
        k32.SetConsoleOutputCP(65001)
        out = open("CONOUT$", "w", encoding="utf-8", errors="replace", buffering=1)
        h = msvcrt.get_osfhandle(out.fileno())
        mode = ctypes.c_uint32()
        if k32.GetConsoleMode(h, ctypes.byref(mode)):
            k32.SetConsoleMode(h, mode.value | 0x0004)   # ENABLE_VIRTUAL_TERMINAL_PROCESSING
        sys.stdout = sys.stderr = out
        out.write("\n")   # 命令提示符已经先返回, 换行后再输出
    except Exception:
        pass


def use_utf8_output():
    """输出被重定向(管道 / 文件, 如 R 的 system2、PowerShell 的 | )时, Windows 默认用
    cp1252 / GBK 等编码, 打印中文会报 UnicodeEncodeError。统一改为 UTF-8, 无法编码的字符替换。"""
    for name in ("stdout", "stderr"):
        stream = getattr(sys, name)
        try:
            if (getattr(stream, "encoding", "") or "").lower().replace("-", "") != "utf8":
                stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def run_command_line() -> int:
    """命令行模式。出错时把错误信息写到输出并返回 1;
    不让异常抛到打包程序外面, 否则窗口版 exe 会弹出对话框一直等待, 定时任务 / 自动打包会卡住。"""
    try:
        parser = build_parser()
        args = parser.parse_args()
        if args.judge:
            return run_judge(args.judge, args.rules)
        if args.cli:
            return run_cli(args)
        parser.print_help()
        return 0
    except SystemExit as e:          # argparse: --help 或参数错误
        return e.code if isinstance(e.code, int) else (0 if e.code is None else 1)
    except Exception:
        try:
            sys.stderr.write(traceback.format_exc())
            sys.stderr.flush()
        except Exception:
            pass
        return 1
