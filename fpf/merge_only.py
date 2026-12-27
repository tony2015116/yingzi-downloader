# -*- coding: utf-8 -*-
"""遗传性状查询、育种值查询、系谱查询：没有清洗规则，只做「合并」。

多次下载的文件按列名对齐合并（表头变化的检查、列名对照、单位换算同其他数据），
同一个体出现在多个文件里时只保留最新下载那份的记录（育种值会重新计算，新的为准；
重复下载、全部场和单个场重叠时也不会出现重复行）。所有列都保留。
"""

from __future__ import annotations

import re

import pandas as pd

from .report import as_reporter, fmt_n
from .schema import norm_key

# 用来识别标题行的列名（有一个能对上即可）
ID_HINTS = ["国标编码", "国标号", "国标编号", "个体号", "耳号", "序号", "猪场", "测定猪场", "品种", "品系",
            "品种品系", "性别", "出生日期"]
_ID_EXACT = {norm_key(x) for x in ("国标编码", "国标号", "国标编号", "个体号", "个体国标编码")}
_PARENT = re.compile(r"父|母|祖|曾|外")


def id_column(columns) -> str | None:
    """个体本身的国标编码列（不是父亲 / 母亲 / 祖辈的国标）。"""
    cols = [c for c in columns if isinstance(c, str)]
    for c in cols:
        if norm_key(c) in _ID_EXACT:
            return c
    for c in cols:
        if "国标" in c and not _PARENT.search(c):
            return c
    return None


def merge_latest(raw: pd.DataFrame, verbose: bool = False, log=print, path_col: str = "_file",
                 dedupe: bool = True, **_) -> pd.DataFrame:
    """合并后去重：同一个体（国标编码）保留最后一个文件（最新下载）里的记录；
    找不到国标编码列时只去掉完全相同的行。输入的文件要按下载先后排好（最新的在最后）。"""
    rep = as_reporter(log if verbose else None)
    df = raw.copy()
    idc = id_column(df.columns)
    n0 = len(df)
    if not dedupe:
        rep.info("不去重: 保留所有文件的全部记录")
    elif idc is not None:
        key = df[idc].astype("string").str.strip().str.upper()
        has = key.notna() & (key != "")
        dup = has & key.duplicated(keep="last")
        df = df[~dup].reset_index(drop=True)
        if dup.any():
            rep.info(f"同一个体在多个文件里出现: 按 {{.field {idc}}} 去重, 保留最新下载的记录, "
                     f"去掉 {fmt_n(int(dup.sum()))} 行")
    else:
        data_cols = [c for c in df.columns if c not in (path_col, "序号")]
        df = df.drop_duplicates(subset=data_cols, keep="last").reset_index(drop=True)
        if len(df) < n0:
            rep.info(f"没有国标编码列: 去掉完全相同的 {fmt_n(n0 - len(df))} 行")
    if "序号" in df.columns:                      # 合并后序号重新连续编号
        df["序号"] = range(1, len(df) + 1)
    rep.success(f"合并完成: {fmt_n(len(df))} 行 × {df.shape[1]} 列")
    return df
