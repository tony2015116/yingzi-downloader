# -*- coding: utf-8 -*-
"""列名稳健处理：平台导出的表头会有小变化（多几列、括号全角半角、加了单位、改了名字），
合并和处理时按「同一列」认出来，认不出的明确报告，绝不悄悄猜。

    norm_key(name)          比较用的写法：全角转半角、去空格、去单位
    unit_of(name)           列名里的单位（kg、头、天……）
    AliasTable              列名对照表：标准列名 ← 别名（自带 + 用户自己加，存在 ~/.fpf_column_alias.json）
    resolve(want, have)     在实际列名里找想要的列：完全相同 → 写法统一后相同 → 对照表；找不到时给相似候选
    unify(headers)          几个表的列名统一成同一套（合并前用），返回改名方案和差异报告
    SchemaBaseline          记住上次看到的表头，下次表头变了就提醒

这个文件只用标准库，下载器（不加载 pandas）也能用。
"""

from __future__ import annotations

import datetime
from . import _clock as clock
import difflib
import json
import os
import re
import unicodedata
from dataclasses import dataclass, field

ALIAS_PATH = os.path.join(os.path.expanduser("~"), ".fpf_column_alias.json")
BASELINE_PATH = os.path.join(os.path.expanduser("~"), ".fpf_schema_baseline.json")

# 括号里是这些就当单位（比较列名时去掉，另外记下来）
_UNIT_WORDS = ("kg", "g", "mg", "t", "mm", "cm", "m", "ml", "l", "%", "‰", "℃", "°c",
               "头", "只", "窝", "胎", "天", "日", "月", "年", "周", "次", "个", "枚", "元", "万元",
               "克", "千克", "公斤", "斤", "吨", "毫米", "厘米", "米", "毫升", "升", "kg/头", "g/天", "g/d",
               "kg/d", "日龄", "岁")
_UNIT_SET = {u.lower() for u in _UNIT_WORDS}
_PAREN = re.compile(r"\(([^()]{1,12})\)")
_UNIT_TAIL = re.compile(r"(?:[,，;；:：]?\s*单位[:：]?\s*([^\s_]{1,8}))$|/\s*(kg|g|头|天|元)$", re.I)
_SPACES = re.compile(r"\s+")
_SEPS = re.compile(r"[-—–·•/\\|]+(?=[^\W\d_]|$)")

# 单位换算：同一列在不同文件里单位不同，数值列换算成参照文件的单位
_UNIT_BASE = {"kg": ("kg", 1.0), "千克": ("kg", 1.0), "公斤": ("kg", 1.0), "g": ("kg", 0.001), "克": ("kg", 0.001),
              "斤": ("kg", 0.5), "t": ("kg", 1000.0), "吨": ("kg", 1000.0),
              "mm": ("mm", 1.0), "毫米": ("mm", 1.0), "cm": ("mm", 10.0), "厘米": ("mm", 10.0),
              "m": ("mm", 1000.0), "米": ("mm", 1000.0)}


def _nfkc(s) -> str:
    return unicodedata.normalize("NFKC", "" if s is None else str(s))


def unit_of(name) -> str:
    """列名里的单位，没有返回空字符串。「分娩窝重（kg）」→ "kg"。"""
    s = _SPACES.sub("", _nfkc(name))
    for m in _PAREN.finditer(s):
        if m.group(1).lower() in _UNIT_SET:
            return m.group(1).lower()
    m = _UNIT_TAIL.search(s)
    if m:
        u = (m.group(1) or m.group(2) or "").lower()
        if u in _UNIT_SET:
            return u
    return ""


def norm_key(name) -> str:
    """比较用的列名写法：全角转半角、去空格、去掉单位、英文转小写、分隔符统一成 "_"。"""
    s = _SPACES.sub("", _nfkc(name))
    s = _PAREN.sub(lambda m: "" if m.group(1).lower() in _UNIT_SET else m.group(0), s)
    m = _UNIT_TAIL.search(s)
    if m and (m.group(1) or m.group(2) or "").lower() in _UNIT_SET:
        s = s[:m.start()]
    s = _SEPS.sub("_", s)
    s = re.sub(r"_+", "_", s).strip("_")
    return s.lower()


def unit_factor(src: str, dst: str):
    """src 单位的数值换算成 dst 单位要乘的数；不能换算返回 None。"""
    a, b = _UNIT_BASE.get((src or "").lower()), _UNIT_BASE.get((dst or "").lower())
    if not a or not b or a[0] != b[0]:
        return None
    return a[1] / b[1]


# --------------------------------------------------------------------------- 列名对照表
# 自带的对照：标准列名 → 平台以前用过、或可能用的别名。写法统一后相同的（括号、空格、单位）不用写在这里。
BUILTIN_ALIASES: dict[str, list[str]] = {
    "后备信息_后备猪批次": ["后备信息_后备批次"],
    "配种结果_结果天数": ["配种结果_配种结果天数"],
    "分娩信息_活仔": ["分娩信息_活仔数", "分娩信息_产活仔数"],
    "分娩信息_健仔": ["分娩信息_健仔数"],
    "分娩信息_死胎": ["分娩信息_死胎数"],
    "分娩信息_木乃伊": ["分娩信息_木乃伊数"],
    "断奶信息_断奶头数": ["断奶信息_断奶仔猪数"],
    "国标编码": ["国标耳号", "猪只国标编码"],
    "品种品系": ["品种/品系"],
}


class AliasTable:
    """标准列名 ← 别名。比较时都用 norm_key，所以括号、空格、单位的差别不用写。"""

    def __init__(self, user: dict | None = None, builtin: dict | None = None):
        self.builtin = {k: list(v) for k, v in (BUILTIN_ALIASES if builtin is None else builtin).items()}
        self.user = {k: list(v) for k, v in (user or {}).items()}
        self._index = {}
        for table in (self.builtin, self.user):           # 用户的在后：同一个别名以用户的为准
            for canon, alist in table.items():
                for a in [canon] + list(alist):
                    if norm_key(a):
                        self._index[norm_key(a)] = canon

    def canonical(self, name) -> str | None:
        """name 对应的标准列名；对照表里没有返回 None。"""
        return self._index.get(norm_key(name))

    def same(self, a, b) -> bool:
        ka, kb = norm_key(a), norm_key(b)
        if ka == kb:
            return True
        ca, cb = self._index.get(ka), self._index.get(kb)
        return ca is not None and ca == cb

    def add(self, canon: str, alias: str):
        self.user.setdefault(canon, [])
        if alias not in self.user[canon]:
            self.user[canon].append(alias)
        self.__init__(self.user, self.builtin)

    def to_json(self) -> dict:
        return {"user": self.user, "saved_at": clock.now().strftime("%Y-%m-%d %H:%M:%S")}


def load_aliases(path: str | None = None) -> AliasTable:
    try:
        with open(path or ALIAS_PATH, encoding="utf-8") as f:
            data = json.load(f)
        user = data.get("user") if isinstance(data, dict) else None
        return AliasTable({str(k): [str(x) for x in v] for k, v in (user or {}).items() if isinstance(v, list)})
    except (OSError, ValueError, AttributeError):
        return AliasTable()


def save_aliases(table: AliasTable, path: str | None = None):
    path = path or ALIAS_PATH
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(table.to_json(), f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


# --------------------------------------------------------------------------- 找列
@dataclass
class Match:
    want: str                  # 想要的列（标准列名）
    found: str | None          # 实际用的列
    how: str = ""              # "exact" / "norm" / "alias" / ""（没找到）
    candidates: list = field(default_factory=list)   # 没找到时：相似的列（不会自动用）


def similar(name, names, n=3, cutoff=0.72) -> list:
    keys = {norm_key(x): x for x in names}
    return [keys[k] for k in difflib.get_close_matches(norm_key(name), list(keys), n=n, cutoff=cutoff)]


def resolve(wants, have, aliases: AliasTable | None = None) -> dict:
    """在实际列名 have 里找 wants 中的每一列。返回 {want: Match}。
    完全相同 → 写法统一后相同 → 对照表认作同一列；都不是就给相似候选（不自动使用）。"""
    aliases = aliases or AliasTable()
    have = [h for h in have if h is not None]
    by_key = {}
    for h in have:
        by_key.setdefault(norm_key(h), h)
    by_canon = {}
    for h in have:
        c = aliases.canonical(h)
        if c is not None:
            by_canon.setdefault(c, h)
    out, used = {}, set()
    for w in wants:
        if w in have and w not in used:
            out[w] = Match(w, w, "exact")
        elif norm_key(w) in by_key and by_key[norm_key(w)] not in used:
            out[w] = Match(w, by_key[norm_key(w)], "norm")
        else:
            c = aliases.canonical(w) or w
            h = by_canon.get(c)
            if h is not None and h not in used:
                out[w] = Match(w, h, "alias")
            else:
                out[w] = Match(w, None, "", similar(w, [x for x in have if x not in used]))
        if out[w].found is not None:
            used.add(out[w].found)
    return out


# --------------------------------------------------------------------------- 几个表统一列名
@dataclass
class Diff:
    """一个表和参照表相比的差别。"""
    label: str
    added: list = field(default_factory=list)          # 参照表没有的列
    missing: list = field(default_factory=list)        # 参照表有、这个表没有的列
    renamed: list = field(default_factory=list)        # [(这个表里的写法, 统一后的列名)]
    units: list = field(default_factory=list)          # [(列名, 这个表的单位, 参照表的单位)]
    suspect: list = field(default_factory=list)        # [(这个表的列, 参照表里相似但没合并的列)]

    def empty(self):
        return not (self.added or self.missing or self.renamed or self.units or self.suspect)


@dataclass
class Unified:
    renames: list            # 每个表：{原列名: 统一后的列名}
    units: list              # 每个表：{统一后的列名: (这个表的单位, 参照单位)}，只列单位不同的
    diffs: list              # 每个表的 Diff（和参照表比）
    ref: int                 # 参照表的序号


def unify(headers: list, labels: list, aliases: AliasTable | None = None, ref: int | None = None,
          ignore=()) -> Unified:
    """几个表的列名统一成同一套（以参照表的写法为准，默认是最后一个、即通常最新的表）。
    写法统一后相同、或对照表认作同一列的，改成同一个名字；单位不同的记下来；
    只在一部分表里出现、又和别的列很像的，列为「疑似改名」（不合并）。"""
    aliases = aliases or AliasTable()
    n = len(headers)
    ref = (n - 1) if ref is None else ref
    ignore = set(ignore)
    # 每个列的「身份」：对照表里的标准列名，否则是 norm_key
    ident = lambda c: ("A:" + aliases.canonical(c)) if aliases.canonical(c) else ("K:" + norm_key(c))  # noqa: E731
    names = {}                                   # 身份 → 统一后的列名（参照表优先，其次第一次出现的写法）
    order = [ref] + [i for i in range(n) if i != ref]
    for i in order:
        for c in headers[i]:
            if c in ignore or c is None:
                continue
            names.setdefault(ident(c), c)
    ref_units = {}
    for i in order:
        for c in headers[i]:
            if c in ignore or c is None:
                continue
            ref_units.setdefault(ident(c), unit_of(c))
    renames, units, diffs = [], [], []
    ref_ids = [ident(c) for c in headers[ref] if c not in ignore and c is not None]
    for i in range(n):
        rn, un = {}, {}
        seen = set()
        d = Diff(labels[i])
        for c in headers[i]:
            if c in ignore or c is None:
                continue
            k = ident(c)
            target = names[k]
            if k in seen:                         # 同一个表里两列认作同一列：不合并，保留原名
                continue
            seen.add(k)
            if target != c:
                rn[c] = target
                if i != ref:
                    d.renamed.append((c, target))
            u, ru = unit_of(c), ref_units.get(k, "")
            if u != ru and (u or ru):
                un[target] = (u, ru)
                if i != ref:
                    d.units.append((target, u or "无", ru or "无"))
        if i != ref:
            mine = [ident(c) for c in headers[i] if c not in ignore and c is not None]
            d.added = [names[k] for k in mine if k not in ref_ids]
            d.missing = [names[k] for k in ref_ids if k not in mine]
            for a in d.added:
                cand = similar(a, d.missing, n=1, cutoff=0.6)
                if cand:
                    d.suspect.append((a, cand[0]))
        renames.append(rn)
        units.append(un)
        diffs.append(d)
    return Unified(renames, units, diffs, ref)


def describe(diff: Diff, limit: int = 6) -> list:
    """Diff → 几行说明。"""
    def few(xs):
        xs = list(xs)
        return "、".join(xs[:limit]) + (f" 等 {len(xs)} 列" if len(xs) > limit else "")
    out = []
    if diff.suspect:
        out.append("疑似改名（没有合并，确认是同一列就在「列名对照」里加一条）："
                   + few(f"「{a}」↔「{b}」" for a, b in diff.suspect))
    if diff.missing:
        out.append("缺少：" + few(diff.missing))
    if diff.added:
        out.append("多出：" + few(diff.added))
    if diff.renamed:
        out.append("列名写法不同、已按同一列合并：" + few(f"「{a}」→「{b}」" for a, b in diff.renamed))
    if diff.units:
        out.append("单位不同：" + few(f"{c}（{a} → {b}）" for c, a, b in diff.units))
    return out


# --------------------------------------------------------------------------- 记住上次的表头
class SchemaBaseline:
    """每类数据记住上次处理 / 下载时的表头；这次不同就提醒。"""

    def __init__(self, path: str | None = None):
        self.path = path = path or BASELINE_PATH
        try:
            with open(path, encoding="utf-8") as f:
                self.data = json.load(f)
            if not isinstance(self.data, dict):
                self.data = {}
        except (OSError, ValueError):
            self.data = {}

    def compare(self, key: str, header: list, aliases: AliasTable | None = None, ignore=()):
        """和上次比：返回 (Diff 或 None（第一次）, 上次的时间)。"""
        old = self.data.get(key)
        if not old or not isinstance(old.get("header"), list):
            return None, ""
        u = unify([old["header"], [c for c in header if c not in ignore]],
                  [f"上次（{old.get('time', '')}）", "这次"], aliases, ref=0, ignore=ignore)
        d = u.diffs[1]
        return d, old.get("time", "")

    def update(self, key: str, header: list, ignore=()):
        self.data[key] = {"header": [c for c in header if c not in ignore and c is not None],
                          "time": clock.now().strftime("%Y-%m-%d %H:%M")}
        try:
            tmp = self.path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.data, f, ensure_ascii=False, indent=1)
            os.replace(tmp, self.path)
        except OSError:
            pass


def require(raw_columns, required, aliases: AliasTable | None = None):
    """处理函数用：必需列按统一写法 / 对照表找。返回 ({实际列名: 标准列名}（需要改名的）, [缺少的列说明])。"""
    found = resolve(list(required), list(raw_columns), aliases or load_aliases())
    rename = {m.found: w for w, m in found.items() if m.found is not None and m.found != w}
    missing = [w + (f"（相似的列：{'、'.join(m.candidates)}；确认是同一列的话在「列名对照」里加一条）"
                    if m.candidates else "") for w, m in found.items() if m.found is None]
    return rename, missing
