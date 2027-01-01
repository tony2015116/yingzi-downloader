# -*- coding: utf-8 -*-
"""读取 -> 处理 -> 导出 一体化流程"""
from __future__ import annotations

import glob
from . import _clock as clock
import os
import re
import time
from dataclasses import dataclass, field
from typing import Callable

import pandas as pd

from . import archive, cleaning, merge_only, transfer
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
    by_time: bool = False                 # True: 文件按修改时间先后读取(最新的在最后; 只合并的任务去重时保留最新)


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
    # 下面三种没有清洗规则：只合并（按列名对齐、同一个体保留最新下载的记录），供「下载后整理」用
    "genetic": Task("genetic", "遗传性状查询", merge_only.merge_latest, required=merge_only.ID_HINTS, by_time=True,
                    default_out="遗传性状_合并", file_filter=lambda name: name.startswith("遗传性状_"),
                    filter_hint="遗传性状_….xlsx"),
    "ebv": Task("ebv", "育种值查询", merge_only.merge_latest, required=merge_only.ID_HINTS, by_time=True,
                default_out="育种值_合并", file_filter=lambda name: name.startswith("育种值_"),
                filter_hint="育种值_….xlsx"),
    "pedigree": Task("pedigree", "系谱查询", merge_only.merge_latest, required=merge_only.ID_HINTS, by_time=True,
                     default_out="系谱_合并", file_filter=lambda name: name.startswith("系谱_"),
                     filter_hint="系谱_….xlsx"),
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
                 baseline_key: str | None = None,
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
    if tk.by_time:
        files = sorted(files, key=lambda f: (os.path.getmtime(f), f))
    if split_type:
        return _run_split_by_type(files, task=task, process=process,
                                  skip="auto" if skip is None else skip,
                                  header_rows="auto" if header_rows is None else header_rows,
                                  header_fill=header_fill, sheet=sheet, on_error=on_error, workers=workers,
                                  options=options, out_path=out_path, fmt=fmt, rules=rules, full_out=full_out,
                                  baseline=baseline, aliases=aliases, rep=rep, t0=t0)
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
    base_diff = base_when = None
    if baseline:
        sb = SchemaBaseline()
        d, when = sb.compare(baseline_key or task, list(raw.columns), aliases or load_aliases(),
                             ignore=[tk.path_col])
        if d is not None and not d.empty():
            base_diff, base_when = d, when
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
    if callable(out_path):                   # 自动命名：按处理结果（日期范围等）定文件名
        out_path = out_path(df)
        df.attrs["out_base"] = out_path
    if out_path:
        rep.h1("导出")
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
        check_path = stem + "_文件核对.csv"
        rows = file_check_rows(info, base_diff, base_when, failures) if (alerts or failures) else []
        if rows:
            write_file_check(check_path, rows)
            n_bad = sum(1 for r in rows if r[0] != "一致")
            rep.info(f"文件核对清单（{n_bad} 个文件 / 工作表有问题，排在最前面）: {{.file {esc(check_path)}}}")
        elif os.path.exists(check_path):
            try:
                os.remove(check_path)
            except OSError:
                pass
    if sb is not None:
        sb.update(baseline_key or task, list(raw.columns), ignore=[tk.path_col])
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


# 自动命名用的日期列（按顺序找，取所有找到的列里最早、最晚的日期）
_DATE_COLS = {
    "transfer": ["转移时间", "转移日期"],
    "archive": ["导出日期"],
}


def auto_out_name(task: str, df: pd.DataFrame, options: dict | None = None, process: bool = True) -> str:
    """自动命名（不含文件夹和扩展名）：功能_内容_最早日期-最晚日期，如
        母猪综合查询_分娩_20250101-20251231、猪只转移_20250101-20250331、遗传性状_合并
    日期按处理结果里的日期列算；没有日期列（遗传性状等）就不加日期。"""
    options = options or {}
    tk = TASKS[task]
    parts = [tk.default_out.split("_")[0]]
    if task == "sow":
        dt = options.get("data_type") or "all"
        parts.append("全部" if dt == "all" else dt)
        cols = (["配种日期", "分娩日期", "断奶日期"] if dt == "all" else [f"{dt}日期"])
        cols += [f"{c[:2]}信息_{c}" for c in cols]                 # 只读取不处理时的原始列名
    else:
        cols = list(_DATE_COLS.get(task, []))
        if task in ("genetic", "ebv", "pedigree"):           # 这三种本来就只合并
            parts.append("合并")
    if not process and "合并" not in parts:
        parts.append("原始合并")                              # 勾了「只读取合并, 不处理」
    lo = hi = None
    for c in cols:
        if c in df.columns:
            v = pd.to_datetime(df[c], errors="coerce").dropna()
            if len(v):
                lo = v.min() if lo is None else min(lo, v.min())
                hi = v.max() if hi is None else max(hi, v.max())
    if lo is not None:
        a, b = lo.strftime("%Y%m%d"), hi.strftime("%Y%m%d")
        parts.append(a if a == b else f"{a}-{b}")
    return "_".join(parts)


def export_path(out_path: str, fmt: str) -> str:
    """导出文件的完整路径(补上扩展名), 和 export_data 的规则一致。"""
    ext = EXPORT_FORMATS[fmt.lower()]
    return out_path if out_path.lower().endswith(ext) else out_path + ext


_TYPE_ORDER = {"转入": 0, "转出": 1}


def _run_split_by_type(files, task, out_path, fmt, rep, t0, options, **kw):
    """猪只转移按转入 / 转出分别「读取 → 处理 → 导出」。
    转入单和转出单的表头本来就不一样(转入: 原场猪只种类 / 本场猪只种类 / 转入数量; 转出: 猪只种类 / 转出数量),
    放在一起合并会被当成表头变化报警, 所以先按文件名里的转移类型分组, 每组单独合并, 也单独记「上次的表头」。"""
    from .transfer import parse_transfer_filename
    groups: dict = {}
    for f in files:
        parts = parse_transfer_filename(os.path.basename(f))
        groups.setdefault((parts[1] if parts and parts[1] else "其他"), []).append(f)
    order = sorted(groups, key=lambda k: (_TYPE_ORDER.get(k, 2), k))
    rep.info(f"按转移类型分别合并: " + "、".join(f"{k} {len(groups[k])} 个文件" for k in order))
    stem = ext = None
    namer = out_path if callable(out_path) else None   # 自动命名：每组按自己的数据定名，再加 _转入 / _转出
    if out_path and not namer:
        stem, ext = os.path.splitext(export_path(out_path, fmt))
        stem = re.sub(r"_(转入|转出)$", "", stem)            # 输出名本来就以 _转入 / _转出 结尾时不重复加
    dfs, written_all, alerts, unread = [], [], [], []
    for k in order:
        rep.h1(f"{TASKS[task].name}（{k}）")
        if namer:
            def target(d, k=k):
                st_, ex_ = os.path.splitext(export_path(namer(d), fmt))
                return f"{st_}_{k}{ex_}"
        else:
            target = f"{stem}_{k}{ext}" if stem else None
        df, w = run_pipeline(groups[k], task=task, options=dict(options), fmt=fmt, log=rep,
                             out_path=target,
                             baseline_key=f"{task}_{k}", **kw)
        dfs.append(df)
        if w:
            written_all.append(w)
        alerts += [f"{k}：{a}" for a in df.attrs.get("schema_alerts") or []]
        unread += list(df.attrs.get("unread") or [])
    out = pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame()
    if namer and not out.empty:
        base = export_path(namer(out), fmt)
    else:
        base = (stem + ext) if stem else None
    out.attrs.update(written_all=written_all, schema_alerts=alerts, unread=unread,
                     out_base=base)   # 不带 _转入 / _转出 的输出名：界面回填、日志用它
    return out, (written_all[0] if written_all else None)


_CHECK_HEAD = ["状态", "文件", "工作表", "列数", "和参照文件相比", "和上次处理相比", "修改时间", "完整路径"]


def file_check_rows(info: dict, base_diff=None, base_when=None, failures=()) -> list:
    """「文件核对」清单：每个读到的文件 / 工作表一行，标出列名、列数和别的不同的，有问题的排在前面。
    参照文件 = 合并时作为标准的那个（最后一个，通常是最新下载的）；
    「和上次相比」= 这次多出的列这个文件有没有、上次有的列这个文件缺不缺。"""
    from .schema import describe
    rows = []
    ref = info.get("ref")
    for t in info.get("tables") or []:
        path, sheet = t.get("source") or (t["label"], "")
        d = t["diff"]
        notes_ref = "（参照文件）" if t.get("ref") else "；".join(describe(d))
        bad_ref = bool(d.missing or d.added or d.suspect or d.units)
        notes_base, bad_base = "", False
        if base_diff is not None:
            cols = t.get("cols") or set()
            add = [c for c in base_diff.added if c in cols]
            miss = [c for c in base_diff.missing if c not in cols]
            sus = [f"「{a}」↔「{b}」" for a, b in base_diff.suspect if a in cols]
            bits = ([f"多出：{'、'.join(add)}"] if add else []) + ([f"缺少：{'、'.join(miss)}"] if miss else []) \
                + ([f"疑似改名：{'、'.join(sus)}"] if sus else [])
            if bits:
                bad_base = True
                notes_base = f"（上次 {base_when}）" + "；".join(bits)
        status = ("和参照文件、上次都不同" if bad_ref and bad_base else "和参照文件不同" if bad_ref
                  else "和上次不同" if bad_base else "一致")
        rows.append([status, os.path.basename(path), sheet, t["ncols"], notes_ref, notes_base,
                     _mtime_text(path), path])
    for path, sheet, why in failures or []:
        rows.append(["读不了", os.path.basename(path), sheet or "", "", str(why).splitlines()[0] if why else "",
                     "", _mtime_text(path), path])
    order = {"读不了": 0, "和参照文件、上次都不同": 1, "和参照文件不同": 2, "和上次不同": 3, "一致": 4}
    rows.sort(key=lambda r: (order.get(r[0], 5), r[6], r[1]))
    return rows


def _mtime_text(path) -> str:
    try:
        return clock.strftime("%Y-%m-%d %H:%M", os.path.getmtime(path))
    except (OSError, TypeError, ValueError):
        return ""


def write_file_check(path: str, rows: list):
    import csv
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(_CHECK_HEAD)
        w.writerows(rows)


def write_changes(path: str, changes: list):
    """列变化记录: 哪个表、什么变化、哪一列、说明。UTF-8 BOM, Excel 能直接打开。"""
    import csv
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["表", "变化", "列", "说明"])
        w.writerows(changes)
