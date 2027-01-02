# -*- coding: utf-8 -*-
"""
组合任务「转群个体性能」—— 转移 + 生长性能 + 育种值，按国标编码合并成一张表
（转出场按类型选，如后备场；转入场勾选，可以是母猪场、公猪站等）
================================================================
一个任务 = 一个月：
  ① 猪只转移：每个转入场作为查询场，转出场、转入场都不限（和「数据下载」页猪只转移默认条件一样，
     共用同一个文件夹）下载这个月的转移单；以前完整下载过的整月直接用已有的文件夹，不重复下载
  ② 读各场转移单的「汇总_转移记录与档案明细.xlsx › 档案明细」，只留转入场是所选转入场、
     转出场属于来源场（默认后备场）的个体
  ③ 用这些个体的国标编码查「遗传性状查询」（默认生长性状，不限场、不限日期）和「育种值查询」
  ④ 以转移明细为主表，按国标编码左连接生长性能（列名加「生长_」）和育种值（加「育种值_」）；
     同一个体有多条生长记录时取结测日期最新的一条，育种值取最新下载的一条
  ⑤ 导出 转群个体性能\\转群_后备场至母猪场_生长_育种值_2026-10.rds（.rds / .csv / .xlsx 在组合任务页选）；
     用到的原始数据（各场转移明细汇总表、生长性能、育种值下载文件）复制一份到
     转群个体性能\\原始数据\\2026-10\\（原文件仍在各功能自己的文件夹里）

合并本身（②④）不需要浏览器，放在 build_table / read_transfer_detail 里，可以单独测试。
"""

import glob
import os
from collections import ChainMap

import yz_core as core
from yz_core import log, sanitize
import task_transfer as tr
import task_genetic as gn
import task_ebv as ev

TITLE = "转群个体性能"
FORMATS = ("rds", "csv", "xlsx")
RAW_DIR = "原始数据"
CONFIG = ChainMap({"DOWNLOAD_DIR": os.path.join(os.path.expanduser("~"), TITLE)}, core.CONFIG)
DEFAULT_SRC_TYPE = "后备场"
GROWTH_PREFIX, EBV_PREFIX = "生长_", "育种值_"
DATE_HINTS = ("结测日期", "测定日期", "结测时间", "测定时间")
STEP_HOOK = None        # 界面设置：STEP_HOOK(步骤键, 状态, {"count":…, "note":…, "path":…})；状态 start / ok / fail / skip / reset


# =====================================================================
# 任务
# =====================================================================
def make_task(start, end, sow_farms, src_farms, src_type=DEFAULT_SRC_TYPE, trait=gn.DEFAULT_TRAIT,
              growth=True, ebv=True, fmt="rds", dest="母猪场", keep_raw=True):
    """start / end：这个月的第一天、最后一天（YYYY-MM-DD）。sow_farms：转入场（名字沿用旧版，不一定是母猪场）；
    dest：转入场的类型说明（用在文件名里，如「母猪场」「公猪站」）。"""
    return {"start": start, "end": end, "month": start[:7], "sow_farms": list(sow_farms),
            "src_farms": list(src_farms), "src_type": src_type, "trait": trait,
            "growth": bool(growth), "ebv": bool(ebv), "fmt": fmt if fmt in FORMATS else "rds",
            "dest": dest or "转入场", "keep_raw": bool(keep_raw)}


def parts_label(task):
    return "_".join(x for x, on in (("生长", task.get("growth")), ("育种值", task.get("ebv"))) if on) or "转移"


def task_name(task):
    return (f"{task['month']} · {task.get('src_type') or '来源场'} → {task.get('dest') or '转入场'} · "
            f"{parts_label(task).replace('_', ' + ')}（{len(task['sow_farms'])} 个转入场）")


EXTS = {"rds": ".rds", "csv": ".csv", "xlsx": ".xlsx"}   # 不导入 pandas，界面启动快


def steps(task):
    """一个任务拆成的步骤：[(键, 显示名), ...]。界面按这个画子行，下载时按键报告进度。"""
    out = [(f"tr:{f}", f"① 转移单 · {f}") for f in task["sow_farms"]]
    out.append(("sel", f"② 筛选来自{task.get('src_type') or '来源场'}的个体"))
    if task.get("growth"):
        out.append(("growth", f"③ 生长性能（{task.get('trait') or gn.DEFAULT_TRAIT}）"))
    if task.get("ebv"):
        out.append(("ebv", "④ 育种值"))
    out.append(("merge", "⑤ 合并导出"))
    return out


def export_table(df, path, fmt):
    """导出：rds / csv 用数据处理的写法；xlsx 用 openpyxl（首行冻结）。返回实际路径。"""
    if fmt != "xlsx":
        from fpf.pipeline import export_data
        return export_data(df, path, fmt)
    import pandas as pd
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    out = df.copy()
    for c in out.columns:
        if isinstance(out[c].dtype, pd.DatetimeTZDtype):
            out[c] = out[c].dt.tz_localize(None)
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        out.to_excel(xw, index=False, sheet_name="明细")
        xw.sheets["明细"].freeze_panes = "A2"
    return path


def copy_raw(task, items, base=None):
    """把这个月用到的原始数据复制到 原始数据\\YYYY-MM\\。items：[(源文件, 新文件名或 None)]。返回文件夹。"""
    import shutil
    folder = os.path.join(base or CONFIG["DOWNLOAD_DIR"], RAW_DIR, task["month"])
    os.makedirs(folder, exist_ok=True)
    n = 0
    for src, name in items:
        if src and os.path.isfile(src):
            try:
                shutil.copy2(src, os.path.join(folder, sanitize(name) if name else os.path.basename(src)))
                n += 1
            except OSError as e:
                log(f"  提示：复制原始数据失败（{os.path.basename(src)}：{e}）")
    return folder, n


def _step(key, state, **info):
    if STEP_HOOK:
        try:
            STEP_HOOK(key, state, info)
        except Exception:
            pass


def out_path(task, base=None):
    flow = f"{task.get('src_type') or '来源场'}至{task.get('dest') or '转入场'}"
    stem = sanitize(f"转群_{flow}_{parts_label(task)}_{task['month']}")
    return os.path.join(base or CONFIG["DOWNLOAD_DIR"], stem + EXTS[task.get("fmt", "rds")])


# =====================================================================
# 读文件 / 合并（不需要浏览器）
# =====================================================================
def _sheet_names(path):
    from python_calamine import CalamineWorkbook
    wb = CalamineWorkbook.from_path(path)
    try:
        return list(wb.sheet_names)
    finally:
        try:
            wb.close()
        except Exception:
            pass


def read_sheet(path, sheet=None, header_rows=None):
    """读一个工作表成 DataFrame；表头行数自动识别（遗传性状、育种值可能是两行表头）。"""
    from fpf.importer import _read_sheet
    from fpf.merge_only import ID_HINTS
    sheet = sheet or _sheet_names(path)[0]
    skip = 0 if header_rows else None
    return _read_sheet(path, sheet, skip, header_rows, "_", "auto", required=ID_HINTS)


def summary_file(folder):
    p = os.path.join(folder, tr.SUMMARY_NAME)
    if os.path.isfile(p):
        return p
    alt = sorted(glob.glob(os.path.join(folder, "汇总_*.xlsx")), key=os.path.getmtime)
    return alt[-1] if alt else None


def read_transfer_detail(folder):
    """一个转移任务文件夹 → 档案明细（每头猪一行，前面带所属转移单的信息）；没有汇总表返回 None。"""
    p = summary_file(folder)
    if not p:
        log(f"  提示：{os.path.basename(folder)} 里没有汇总表，跳过")
        return None
    if "档案明细" not in _sheet_names(p):
        return None
    df = read_sheet(p, "档案明细", header_rows=1)
    return df if len(df) else None


def _col(df, *names):
    for n in names:
        if n in df.columns:
            return n
    return None


def _key(s):
    return s.astype("string").str.strip().str.upper()


def select_source(detail, src_farms, dest_farms=None):
    """只留转出场属于来源场（如后备场）、转入场属于所选转入场的个体。
    转移单按「转出场、转入场都不限」下载，查询场自己转出的单据也在里面，靠转入场这一条去掉。"""
    c = _col(detail, "所属转出场", "转出场")
    if c is None:
        raise RuntimeError("转移明细里没有「转出场」列，无法判断是不是从后备场转来的")
    src = {str(x).strip() for x in src_farms}
    keep = detail[c].astype("string").str.strip().isin(src)
    if dest_farms:
        d = _col(detail, "所属转入场", "转入场")
        if d is None:
            raise RuntimeError("转移明细里没有「转入场」列")
        keep &= detail[d].astype("string").str.strip().isin({str(x).strip() for x in dest_farms})
    return detail[keep.fillna(False)].reset_index(drop=True)


def _latest(df, idc):
    """同一个体只留一条：有结测 / 测定日期列时取最新日期，否则取最后一条（最新下载）。"""
    import pandas as pd
    df = df.copy()
    df["__k"] = _key(df[idc])
    df = df[df["__k"].notna() & (df["__k"] != "")]
    dc = next((c for c in df.columns for h in DATE_HINTS if isinstance(c, str) and h in c), None)
    if dc is not None:
        df["__d"] = pd.to_datetime(df[dc], errors="coerce")
        df = df.sort_values("__d", kind="stable", na_position="first").drop(columns="__d")
    return df.drop_duplicates("__k", keep="last")


def build_table(detail, growth=None, ebv=None):
    """转移明细（主表）按国标编码左连接生长性能、育种值。返回 (表, {"生长": 匹配头数, "育种值": 匹配头数})。"""
    from fpf.merge_only import id_column
    idc = id_column(detail.columns)
    if idc is None:
        raise RuntimeError("转移明细里没有国标编码列")
    out = detail.copy()
    out["__k"] = _key(out[idc])
    stats = {}
    for label, df, prefix in (("生长", growth, GROWTH_PREFIX), ("育种值", ebv, EBV_PREFIX)):
        if df is None:
            continue
        gid = id_column(df.columns)
        if gid is None or not len(df):
            log(f"  提示：{label}结果里没有国标编码列或没有数据，不合并")
            stats[label] = 0
            continue
        one = _latest(df, gid).drop(columns=[gid])
        one = one.rename(columns={c: prefix + str(c) for c in one.columns if c != "__k"})
        stats[label] = int(out["__k"].isin(set(one["__k"])).sum())
        out = out.merge(one, on="__k", how="left")
    return out.drop(columns="__k"), stats


def codes_of(detail):
    """主表里的国标编码（去重、保持原样；不像编码的内容去掉）。"""
    from fpf.merge_only import id_column
    idc = id_column(detail.columns)
    if idc is None:
        raise RuntimeError("转移明细里没有国标编码列")
    vals = [str(v).strip() for v in detail[idc].dropna()]
    codes, bad = gn.parse_codes("\n".join(vals))
    if bad:
        log(f"  提示：{len(bad)} 个国标编码格式不对，不查询（如 {bad[0]}）")
    return codes


# =====================================================================
# 下载（在同一个浏览器里依次进入 猪只转移 → 遗传性状查询 → 育种值查询）
# =====================================================================
def _enter(driver, adapter):
    if adapter.begin:
        adapter.begin()
    adapter.enter(driver)


def download_task(driver, task):
    import pandas as pd
    from fpf.pipeline import export_data
    name = task_name(task)
    log(f"---- 开始组合任务：{TITLE} {name} ----")
    tr.CONFIG["MANUAL_PARAMS"] = False
    _step("", "reset")
    cur = {"key": None}

    def begin(key):
        cur["key"] = key
        _step(key, "start")

    def done(key, **info):
        cur["key"] = None
        _step(key, "ok", **info)

    try:
        return _run(driver, task, begin, done, pd, export_data)
    except BaseException as e:
        if cur["key"]:
            _step(cur["key"], "stopped" if isinstance(e, core.StopRequested) else "fail",
                  note=f"{type(e).__name__}: {str(e)[:100]}")
        raise


def _run(driver, task, begin, done, pd, export_data):
    # ① 转移单：各转入场作为查询场，转出场、转入场都不限（和数据下载页默认条件一样，共用文件夹）
    details, on_tr = [], True              # 任务开始时已在猪只转移页面（见 _goto）
    raw = []                               # 要复制到「原始数据」的文件
    for farm in task["sow_farms"]:
        core.check_stop()
        key = f"tr:{farm}"
        begin(key)
        g = tr.make_group(farm, task["start"], task["end"])
        info = tr.skip_info(g)
        if info:
            folder, n = info
            log(f"① {farm}：这个月以前已完整下载，直接使用")
            note, count = "以前已完整下载，直接使用", (f"{n} 张单" if n is not None else "")
        else:
            if not on_tr:
                _enter(driver, tr.ADAPTER)
                on_tr = True
            log(f"① {farm}：下载 {task['month']} 的转移单（转出场、转入场不限）")
            res = tr.download_one_group(driver, g)
            folder = res.get("path") if res else None
            if not folder:
                log(f"① {farm}：这个月没有转移单")
                done(key, count="0 张单", note="这个月没有转移单")
                continue
            count = f"{res.get('total', '')} 张单" if res.get("total") is not None else ""
            note = core.rel_to(folder, os.path.dirname(tr.CONFIG["DOWNLOAD_DIR"]))
        df = read_transfer_detail(folder)
        if df is not None:
            details.append(df)
            raw.append((summary_file(folder), f"转移明细_{farm}_{task['month']}.xlsx"))
        done(key, count=count, note=note, path=folder)

    begin("sel")
    if not details:
        log("没有转入明细，本月无数据")
        done("sel", count="0 头", note="没有转入明细")
        return None
    detail = pd.concat(details, ignore_index=True, sort=False)
    # ② 只留从来源场（后备场）转来的个体
    detail = select_source(detail, task["src_farms"], task["sow_farms"])
    src_name = task.get("src_type") or "来源场"
    if not len(detail):
        log(f"② 本月没有从{src_name}转入的个体")
        done("sel", count="0 头", note=f"没有从{src_name}转入的个体")
        return None
    codes = codes_of(detail)
    log(f"② 从{src_name}转入 {len(detail)} 头（国标编码 {len(codes)} 个）")
    done("sel", count=f"{len(detail)} 头", note=f"国标编码 {len(codes)} 个")

    # ③ 生长性能、育种值
    growth = ebv_df = None
    if task.get("growth") and codes:
        core.check_stop()
        begin("growth")
        _enter(driver, gn.ADAPTER)
        r = gn.download_task(driver, gn.make_task("", "", "", codes, task.get("trait") or gn.DEFAULT_TRAIT))
        growth = read_sheet(r["path"]) if r and r.get("path") else pd.DataFrame()
        if r and r.get("path"):
            raw.append((r["path"], None))
        log(f"③ 生长性能：{len(growth)} 条")
        done("growth", count=f"{len(growth)} 条",
             note=os.path.basename(r["path"]) if r and r.get("path") else "没有查到数据",
             path=r.get("path") if r else None)
    if task.get("ebv") and codes:
        core.check_stop()
        begin("ebv")
        _enter(driver, ev.ADAPTER)
        r = ev.download_task(driver, ev.make_task(codes))
        ebv_df = read_sheet(r["path"]) if r and r.get("path") else pd.DataFrame()
        if r and r.get("path"):
            raw.append((r["path"], None))
        log(f"③ 育种值：{len(ebv_df)} 条")
        done("ebv", count=f"{len(ebv_df)} 条",
             note=os.path.basename(r["path"]) if r and r.get("path") else "没有查到数据",
             path=r.get("path") if r else None)

    # ④ 合并、⑤ 导出
    begin("merge")
    table, stats = build_table(detail, growth, ebv_df)
    out = export_table(table, out_path(task), task.get("fmt", "rds"))
    if task.get("keep_raw", True):
        rf, n = copy_raw(task, raw)
        log(f"④ 原始数据 {n} 个文件已复制到：{rf}")
    note = "、".join(f"{k} {v} 头" for k, v in stats.items())
    miss = "；".join(f"{len(table) - v} 头没查到{k}" for k, v in stats.items() if v < len(table))
    log(f"④ 已导出：{out}（{len(table)} 头" + (f"；查到 {note}" if note else "") + "）")
    done("merge", count=f"{len(table)} 头", note=(f"查到 {note}" if note else "") + (f"；{miss}" if miss else "")
         + ("；原始数据在「原始数据」文件夹" if task.get("keep_raw", True) else ""), path=out)
    return {"path": out, "total": len(table), "rows": len(table), "stats": stats}


def _goto(driver):
    tr.ADAPTER.goto(driver)


def _reload(driver):
    tr.ADAPTER.enter(driver)


ADAPTER = core.Adapter(goto=_goto, run=download_task, reload=_reload, name=task_name,
                       download_dir=lambda: tr.CONFIG["DOWNLOAD_DIR"], title=TITLE,
                       open_session=lambda u, p: tr.ADAPTER.open_session(u, p), begin=tr.ADAPTER.begin)
