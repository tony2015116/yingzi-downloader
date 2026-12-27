# -*- coding: utf-8 -*-
"""读取 -> 处理 -> 导出 一体化流程"""
from __future__ import annotations

import glob
import os
import time
from dataclasses import dataclass, field
from typing import Callable

import pandas as pd

from . import archive, cleaning, transfer
from .importer import _fail_line, import_xlsx
from .rds_writer import write_rds
from .report import as_reporter, esc, fmt_n, fmt_size
from .rules import BreedRules, use_rules
from .schema import SchemaBaseline, describe, load_aliases

@dataclass
class Task:
    """一个处理任务(对应界面上的一个页签)"""
    key: str                       # 命令行 --task 用
    name: str                      # 页签 / 日志标题
    func: Callable                 # func(raw, verbose=, log=, **options) -> DataFrame
    required: list = field(default_factory=list)   # 必需列(用于自动识别标题、报错提示)
    skip: int | None = None        # 默认跳过行数; None = 自动识别
    header_rows: int | None = None # 默认标题行数; None = 自动识别
    path_col: str | None = "_file" # 读取时追加的完整路径列(同 mintyr import_xlsx 的 path_col)
    default_out: str = "结果"       # 默认输出文件名(不含扩展名)
    file_filter: Callable | None = None   # 文件名筛选: filter(文件名) -> bool; 不符合的不读取
    filter_hint: str = ""                 # 筛选规则说明(用于提示)
    sheet: str = "1"                      # 默认读取的工作表: "1" = 第一个(下载的文件后面可能有说明表); "" = 全部


TASKS = {
    "sow": Task("sow", "母猪综合查询", cleaning.clean_production_data,
                required=[src for _, src in cleaning.SELECT_MAP],
                default_out="母猪综合查询_清洗"),
    "transfer": Task("transfer", "猪只转移", transfer.process_transfer,
                     required=transfer.REQUIRED, skip=0, header_rows=1, path_col="_file",
                     default_out="猪只转移_清洗",
                     file_filter=lambda name: transfer.parse_transfer_filename(name) is not None,
                     filter_hint=transfer.FILENAME_PATTERN_HINT),
    "archive": Task("archive", "母猪档案", archive.process_archive,
                    required=archive.REQUIRED, skip=0, header_rows=1, path_col="_file",
                    default_out="母猪档案_清洗",
                    file_filter=lambda name: archive.parse_archive_filename(name) is not None,
                    filter_hint=archive.FILENAME_PATTERN_HINT),
}

# 导出格式: 名称 -> 扩展名
EXPORT_FORMATS = {
    "rds": ".rds",           # R 原生, gzip 压缩(与 saveRDS 默认相同)
    "csv": ".csv",           # 通用(UTF-8 BOM, Excel 可直接打开)
}


def scan_inputs(paths: list[str]) -> tuple[list[str], list[str]]:
    """文件 + 文件夹(递归) -> (xlsx 列表, 被忽略的 Excel 临时文件 ~$xxx.xlsx)"""
    out = []
    for p in paths:
        if os.path.isdir(p):
            found = []
            for ext in ("xlsx", "xlsm", "xls", "XLSX", "XLSM", "XLS"):
                found += glob.glob(os.path.join(p, "**", f"*.{ext}"), recursive=True)
            out += sorted(set(found))   # 文件夹内按路径排序, 结果顺序固定
        else:
            out.append(p)
    out = list(dict.fromkeys(os.path.normpath(f) for f in out))
    temp = [f for f in out if os.path.basename(f).startswith("~$")]
    return [f for f in out if f not in temp], temp


def collect_xlsx(paths: list[str]) -> list[str]:
    """文件 + 文件夹(递归) -> xlsx 列表; 忽略 Excel 临时文件 ~$xxx.xlsx"""
    return scan_inputs(paths)[0]


def _name_list(paths: list[str], limit: int = 8) -> list[str]:
    items = [f"{{.file {esc(os.path.basename(f))}}} {{.dim ({esc(os.path.dirname(os.path.abspath(f)))})}}"
             for f in paths[:limit]]
    if len(paths) > limit:
        items.append(f"… 还有 {len(paths) - limit} 个")
    return items


def export_data(df: pd.DataFrame, path: str, fmt: str) -> str:
    fmt = fmt.lower()
    if fmt not in EXPORT_FORMATS:
        raise ValueError(f"不支持的导出格式: {fmt}, 可选: {', '.join(EXPORT_FORMATS)}")
    root, ext = os.path.splitext(path)
    want = EXPORT_FORMATS[fmt]
    if ext.lower() != want:
        path = root + want if ext.lower() in (".rds", ".csv") \
            else path + want
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)

    if fmt == "rds":
        write_rds(df, path, compress=True, level=1)
    else:
        out = df.copy()
        for c in out.columns:
            if pd.api.types.is_datetime64_any_dtype(out[c]) and \
                    not isinstance(out[c].dtype, pd.DatetimeTZDtype):
                nn = out[c].dropna()
                if (nn.dt.normalize() == nn).all():
                    out[c] = out[c].dt.strftime("%Y-%m-%d")
        out.to_csv(path, index=False, encoding="utf-8-sig")
    return path


def run_pipeline(files: list[str], task: str = "sow", process: bool = True,
                 skip: int | str | None = "default", header_rows: int | str | None = "default",
                 header_fill: str = "auto", sheet=None, on_error: str = "warn",
                 workers: int = 1, options: dict | None = None,
                 out_path: str | None = None, fmt: str = "rds",
                 rules: BreedRules | None = None,
                 full_out: bool = True, baseline: bool = True, aliases=None,
                 log=print, **legacy) -> tuple[pd.DataFrame, str | None]:
    """读取 -> 处理 -> 导出

    task:    TASKS 中的键 ("sow" 母猪综合查询 / "transfer" 猪只转移)
    process: False 时只读取合并, 不做处理
    skip / header_rows: "default" 用任务默认值, "auto" 自动识别, 或具体数字
    options: 传给处理函数的参数, 如母猪综合查询的 data_type / drop_missing_date
    rules:   品种品系判定规则; None = 内置默认
    full_out: 同时导出一份「完整合并」数据(文件名加「_完整合并」): 和处理结果同样的行、处理过的列名和值,
             再加上原始数据里没选用的其他列, 一列不删。处理结果本身已含所有列的任务(猪只转移、母猪档案)不另外导出
    baseline: 和上次处理时的表头比较, 不同就提醒; 处理完记下这次的表头
    log:     report.Reporter 或普通函数(如 print)

    表头有变化时(多了 / 少了列、列名写法不同、单位不同、疑似改名), 合并时按同一列对齐并报告,
    导出文件旁另写一份「_列变化记录.csv」。结果的 attrs["schema_alerts"] 是提醒的条目(没有就是空列表)。
    """
    rep = as_reporter(log)
    t0 = time.perf_counter()
    tk = TASKS[task]
    options = dict(options or {})
    split_type = bool(options.pop("split_by_type", False)) and task == "transfer"   # 猪只转移: 按转入 / 转出分别导出
    # 兼容旧参数: processor="仅读取(不处理)", data_type=..., drop_missing_date=...
    if legacy.pop("processor", None) == "仅读取(不处理)":
        process = False
    options.update({k: legacy.pop(k) for k in ("data_type", "drop_missing_date") if k in legacy})
    if legacy:
        raise TypeError(f"未知参数: {', '.join(legacy)}")

    files, temp = scan_inputs(files)
    if not files:
        raise ValueError("没有找到 xlsx 文件")

    def _opt(v, default):
        if v is None or str(v).strip().lower() == "default":
            return default
        return None if str(v).strip().lower() in ("auto", "") else int(v)
    skip, header_rows = _opt(skip, tk.skip), _opt(header_rows, tk.header_rows)

    # ---------------- 读取 ----------------
    rep.h1(f"读取: {tk.name}")
    hdr = ("自动识别" if skip is None and header_rows is None else
           f"跳过 {'自动' if skip is None else skip} 行, "
           f"标题 {'自动' if header_rows is None else header_rows} 行")
    if temp:
        rep.info(f"忽略 {len(temp)} 个 Excel 临时文件 ({{.file ~$}} 开头, 是 Excel 打开文件时自动生成的)")
    if tk.file_filter is not None:
        keep = [f for f in files if tk.file_filter(os.path.basename(f))]
        skipped = [f for f in files if f not in keep]
        if skipped:
            rep.info(f"跳过 {len(skipped)} 个文件名不符合规则的文件 "
                     f"(应为 {{.dim {esc(tk.filter_hint)}}}):", _name_list(skipped))
        if not keep:
            raise ValueError(f"没有文件名符合规则的文件, 文件名应为:\n  - {tk.filter_hint}")
        files = keep
    rep.info(f"共 {len(files)} 个文件, 标题: {hdr}"
             + (f", 并行 {workers} 进程" if workers > 1 else ""))

    failures: list = []
    raw = import_xlsx(files, combine=True, sheet=sheet, skip=skip,
                      header_rows=header_rows, header_fill=header_fill,
                      file_col=None, sheet_col=None, path_col=tk.path_col,
                      workers=workers, verbose=True, on_error=on_error,
                      required=tk.required, log=rep, summary=False, failures=failures, aliases=aliases)
    if failures:
        rep.warn(f"{len(failures)} 个文件 / 工作表无法读取, 已跳过:",
                 [_fail_line(*x) for x in failures])
    t1 = time.perf_counter()
    rep.success(f"读取完成: {fmt_n(raw.shape[0])} 行 × {raw.shape[1]} 列", elapsed=t1 - t0)

    # ---------------- 表头检查: 合并的文件之间 / 和上次相比 ----------------
    info = raw.attrs.get("schema") or {}
    alerts = [f"{'、'.join(who[:3])}{' 等' if len(who) > 3 else ''}：{'；'.join(lines)}"
              for lines, who in info.get("diffs", [])]
    changes = list(info.get("changes", []))
    sb = None
    if baseline:
        sb = SchemaBaseline()
        d, when = sb.compare(task, list(raw.columns), aliases or load_aliases(), ignore=[tk.path_col])
        if d is not None and not d.empty():
            lines = describe(d)
            rep.danger(f"表头和上次处理时（{esc(when)}）不同, 请核对:", [esc(x) for x in lines])
            alerts.append(f"和上次处理时（{when}）相比：{'；'.join(lines)}")
            changes += [("和上次相比", "多出的列", c, "") for c in d.added]
            changes += [("和上次相比", "缺少的列", c, "") for c in d.missing]
            changes += [("和上次相比", "疑似改名（未合并）", a, b) for a, b in d.suspect]

    # ---------------- 处理 ----------------
    if process:
        rep.h1(f"处理: {tk.name}")
        if rules is None:
            rep.info("品种品系规则: 内置默认")
        else:
            when = f", 保存于 {esc(rules.saved_at)}" if rules.saved_at else ""
            rep.info(f"品种品系规则: {{.strong 自定义}} ({esc(rules.summary())}{when})")
        full: list = []
        with use_rules(rules):
            df = tk.func(raw, verbose=True, log=rep, full_out=full, **options)
        t2 = time.perf_counter()
        rep.success(f"处理完成: {fmt_n(df.shape[0])} 行 × {df.shape[1]} 列", elapsed=t2 - t1)
    else:
        df = raw

    # ---------------- 导出 ----------------
    written = None
    if out_path:
        rep.h1("导出")
        if split_type and process and "转移类型" in df.columns:
            written_all = export_by_type(df, out_path, fmt, rep)
            written = written_all[0] if written_all else None
            df.attrs["written_all"] = written_all
            stem = os.path.splitext(export_path(out_path, fmt))[0]
        else:
            with rep.step(f"写出 {fmt}") as st:
                written = export_data(df, out_path, fmt)
                st.done = (f"已导出 {{.file {esc(written)}}} "
                           f"{{.dim ({fmt_size(os.path.getsize(written))})}}")
            stem = os.path.splitext(written)[0]
        if full_out and process:
            if full:
                with rep.step("写出完整合并数据（处理过、不删列）") as st:
                    fp = export_data(full[0], stem + "_完整合并" + EXPORT_FORMATS[fmt.lower()], fmt)
                    st.done = (f"已导出完整合并数据 {{.file {esc(fp)}}} "
                               f"{{.dim ({fmt_n(full[0].shape[0])} 行 × {full[0].shape[1]} 列, "
                               f"{fmt_size(os.path.getsize(fp))})}}")
            else:
                rep.info(f"{tk.name}的处理结果本身就保留了所有列, 不另外导出完整合并数据")
        log_path = stem + "_列变化记录.csv"
        if changes:
            write_changes(log_path, changes)
            rep.info(f"列变化记录: {{.file {esc(log_path)}}}")
        elif os.path.exists(log_path):
            try:
                os.remove(log_path)                 # 上次留下的记录已经过时
            except OSError:
                pass
    if sb is not None:
        sb.update(task, list(raw.columns), ignore=[tk.path_col])
    rep.text("")
    if failures:
        rep.warn(f"有 {len(failures)} 个文件 / 工作表没有读取, 结果中不包含它们 (原因见「读取」部分)")
    rep.success(f"{{.strong 全部完成}}: {fmt_n(df.shape[0])} 行 × {df.shape[1]} 列",
                elapsed=time.perf_counter() - t0)
    df.attrs["unread"] = [(p, sh, why) for p, sh, why in failures]
    df.attrs["schema_alerts"] = alerts
    if alerts:
        rep.danger(f"注意：表头有变化（{len(alerts)} 处），结果已按同一列对齐，请核对（见上面「表头」的提醒）")
    return df, written


def export_path(out_path: str, fmt: str) -> str:
    """导出文件的完整路径(补上扩展名), 和 export_data 的规则一致。"""
    ext = EXPORT_FORMATS[fmt.lower()]
    return out_path if out_path.lower().endswith(ext) else out_path + ext


def export_by_type(df: pd.DataFrame, out_path: str, fmt: str, rep) -> list:
    """猪只转移按「转移类型」(转入 / 转出 / …) 分别导出: 输出名后加「_转入」「_转出」。返回写出的文件。"""
    stem, ext = os.path.splitext(export_path(out_path, fmt))
    kinds = df["转移类型"].astype("object").where(df["转移类型"].notna(), "未知")
    order = sorted(kinds.unique(), key=lambda k: ({"转入": 0, "转出": 1}.get(k, 2), str(k)))
    out = []
    for k in order:
        part = df[kinds == k].reset_index(drop=True)
        with rep.step(f"写出 {fmt}（{k}）") as st:
            p = export_data(part, f"{stem}_{k}{ext}", fmt)
            st.done = (f"已导出{esc(str(k))} {{.file {esc(p)}}} "
                       f"{{.dim ({fmt_n(len(part))} 行, {fmt_size(os.path.getsize(p))})}}")
        out.append(p)
    return out


def write_changes(path: str, changes: list):
    """列变化记录: 哪个表、什么变化、哪一列、说明。UTF-8 BOM, Excel 能直接打开。"""
    import csv
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["表", "变化", "列", "说明"])
        w.writerows(changes)
