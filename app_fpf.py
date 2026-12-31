# -*- coding: utf-8 -*-
"""数据处理（原「FPF 数据处理工具」，代码在 fpf/ 里，原样保留，和 R 版逐格比对过的结果不变）。

这里只负责接到下载器里：
    ProcessPage           「数据处理」页：母猪综合查询 / 猪只转移 / 母猪档案 / 品种品系判定
    after_download()       下载完把本次的文件整理成 R 能读的 .rds（勾选了「下载后整理」的功能）
    run_command_line()     命令行 --cli / --judge，和独立版 FPF数据处理.exe 的用法相同

pandas 很大，只在用到时才导入：不打开「数据处理」页、不勾选「下载后整理」就不会加载，启动速度不受影响。
"""

import json
import os
import re
import sys
import time

# 和独立版 FPF 共用设置和自定义规则文件：以前在独立版里的设置、规则直接能用
CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".fpf_tool.json")

# 下载器的功能 → 数据处理的任务
# 下载器的功能键（app_gui.KINDS）→ 数据处理的任务。注意下载器里母猪档案的键是 "sow"
AFTER_KINDS = {"report": "sow", "transfer": "transfer", "sow": "archive",
               "genetic": "genetic", "ebv": "ebv", "pedigree": "pedigree"}
# 只合并、不清洗的三种：文件名前缀 → 按文件名第几段分组（None = 不分组）
_MERGE_ONLY = {"genetic": ("遗传性状", 1), "ebv": ("育种值", 1), "pedigree": ("系谱", None)}
AFTER_HINT = "下载后整理成 R 文件（.rds）"
FORMAT_NAMES = {"rds": "R 文件（.rds）", "csv": "CSV 文件（.csv）"}     # 和 fpf.pipeline.EXPORT_FORMATS 对应


def after_format(kind, cfg=None):
    """「下载后整理」用的导出格式 = 「数据处理」页里这个功能选的格式（rds / csv）。不导入 pandas。"""
    task = AFTER_KINDS.get(kind)
    t = (cfg if cfg is not None else load_cfg()).get(task) or {}
    fmt = t.get("format", "rds") if isinstance(t, dict) else "rds"
    return fmt if fmt in FORMAT_NAMES else "rds"


def after_label(kind, cfg=None):
    """勾选框文字，如「下载后整理成 CSV 文件（.csv）」；遗传性状 / 育种值 / 系谱只合并，写「合并成」。"""
    verb = "合并成" if AFTER_KINDS.get(kind) in _MERGE_ONLY else "整理成"
    return f"下载后{verb} {FORMAT_NAMES[after_format(kind, cfg)]}"


def load_cfg():
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            cfg = json.load(f)
    except Exception:
        return {}
    if "sow" not in cfg and "files" in cfg:          # 独立版的旧设置
        cfg = {"sow": cfg}
    return cfg if isinstance(cfg, dict) else {}


# ---------------------------------------------------------------------------- 界面
class _Scale:
    """代替 fpf.gui.UIScale：字号由下载器统一缩放，这里只管表格列宽和换行宽度。"""

    def __init__(self, app):
        self.app = app
        self.trees, self.callbacks = [], []

    @property
    def factor(self):
        return self.app.zoom

    def px(self, n):
        return int(round(self.app.px(n) * self.app.zoom))

    def register_tree(self, tree, widths):
        self.trees.append((tree, widths))
        for col, w in widths.items():
            tree.column(col, width=self.px(w))

    def refresh(self):
        import tkinter as tk
        for tree, widths in list(self.trees):
            try:
                for col, w in widths.items():
                    tree.column(col, width=self.px(w))
            except tk.TclError:
                self.trees.remove((tree, widths))
        for cb in self.callbacks:
            try:
                cb()
            except tk.TclError:
                pass


class ProcessPage:
    """「数据处理」页。fpf.gui 的页签类需要的 app 接口：cfg、save_cfg()、breed。"""

    MONO_PT = 9

    def __init__(self, app, parent):
        import tkinter.font as tkfont
        from tkinter import ttk
        import fpf.gui as fg
        self.app, self.root = app, app.root
        self.ui = _Scale(app)
        fg.UI = self.ui
        pal = getattr(app, "theme_fpf", None)            # 下载器的「外观」（浅色 / 深色）
        if pal:
            fg.PALETTE.update({k: v for k, v in pal.items() if k != "log"})
            fg.LogView.COLORS = dict(pal["log"])
        self._fonts = [tkfont.Font(root=self.root, name=fg.MONO, family=app.mono, exists=False),
                       tkfont.Font(root=self.root, name=fg.MONO_BOLD, family=app.mono, weight="bold", exists=False)]
        self.set_zoom(app.zoom)
        self.cfg = load_cfg()
        self.nb = ttk.Notebook(parent)
        self.nb.pack(fill="both", expand=True)
        self.tabs = {key: fg.TaskTab(self, self.nb, key, builder) for key, builder in fg.TAB_SPECS}
        self.breed = fg.BreedTab(self, self.nb)
        self.alias = AliasTab(self, self.nb)
        for t in self.tabs.values():
            t.btn_run.configure(text="开始处理")
        self._frames = {k: t.frame for k, t in self.tabs.items()}
        self._frames["breed"] = self.breed.frame
        self._frames["alias"] = self.alias.frame
        if self.cfg.get("tab_key") in self._frames:
            self.nb.select(self._frames[self.cfg["tab_key"]])
        # 参数一改就保存（停手 0.6 秒后存一次）：「下载后整理」读的是保存的设置，不用再点「开始处理」或重开程序
        self._save_job = None
        for obj in list(self.tabs.values()) + [self.breed]:
            for var in _tk_vars(obj):
                var.trace_add("write", lambda *a: self.save_soon())

    def set_zoom(self, z):
        for f in self._fonts:
            f.configure(size=max(6, round(self.MONO_PT * z)))
        self.ui.refresh()

    def save_soon(self, delay=600):
        if self._save_job is not None:
            try:
                self.root.after_cancel(self._save_job)
            except Exception:
                pass
        self._save_job = self.root.after(delay, self._save_now)

    def _save_now(self):
        self._save_job = None
        self.save_cfg()

    def save_cfg(self):
        data = dict(self.cfg)
        data.update({k: t.config() for k, t in self.tabs.items()})
        data["breed"] = self.breed.config()
        try:
            cur = str(self.nb.select())
            data["tab_key"] = next((k for k, f in self._frames.items() if str(f) == cur), "sow")
        except Exception:
            pass
        self.cfg = data
        refresh = getattr(self.app, "refresh_after_labels", None)
        if refresh:                                # 导出格式改了，下载页「下载后整理成 … 文件」跟着变
            try:
                refresh(data)
            except Exception:
                pass
        try:                                       # 先写临时文件再替换：下载线程同时读也不会读到半个文件
            tmp = CONFIG_PATH + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
            os.replace(tmp, CONFIG_PATH)
        except Exception:
            pass

    def busy(self):
        return any(t.running for t in self.tabs.values())


def fg_palette():
    import fpf.gui as fg
    return fg.PALETTE


def _tk_vars(obj):
    """对象上的 tkinter 变量（直接的属性，或放在字典里的）。"""
    import tkinter as tk
    out = []
    for v in vars(obj).values():
        if isinstance(v, tk.Variable):
            out.append(v)
        elif isinstance(v, dict):
            out += [x for x in v.values() if isinstance(x, tk.Variable)]
    return out


def _seen_columns(schema):
    """「上次的表头」记录里出现过的所有列名（每类数据各记一份），给「标准列名」下拉框用。"""
    try:
        data = schema.SchemaBaseline().data
    except Exception:
        return set()
    out = set()
    for rec in (data or {}).values():
        if isinstance(rec, dict):
            out |= {str(c) for c in rec.get("header") or [] if c and not str(c).startswith("Unnamed")}
    return out


class AliasTab:
    """「列名对照」页签：平台改了列名时，在这里把新列名对到标准列名上，不用等新版本。"""

    def __init__(self, page, nb):
        import tkinter as tk
        from tkinter import ttk
        from fpf import schema
        from fpf.cleaning import SELECT_MAP
        from fpf import transfer
        self.page, self.schema = page, schema
        self.table = schema.load_aliases()
        self.frame = f = ttk.Frame(nb, padding=(12, 10))
        nb.add(f, text="  列名对照  ")
        f.columnconfigure(0, weight=1)
        f.rowconfigure(2, weight=1)
        ttk.Label(f, style="Hint.TLabel", wraplength=page.ui.px(900), justify="left", text=(
            "对所有数据都有效：母猪综合查询、猪只转移、母猪档案、遗传性状、育种值、系谱，"
            "数据处理页和「下载后整理」都按这张表对列。"
            "合并和处理时，列名会先统一写法再比较：全角或半角括号、空格、单位（如「（kg）」「(头)」）的差别自动认作同一列。"
            "平台把列改了名字时（例如「活仔」改成「活仔数」），在这里加一条对照，处理时就按标准列名使用。"
            "自带的对照显示为灰色，不能删除；自己加的保存在本机。")).grid(row=0, column=0, sticky="w")
        bar = ttk.Frame(f)
        bar.grid(row=1, column=0, sticky="ew", pady=(10, 6))
        ttk.Label(bar, text="标准列名").pack(side="left")
        names = sorted({src for _, src in SELECT_MAP} | set(transfer.REQUIRED) | set(schema.BUILTIN_ALIASES)
                       | _seen_columns(schema))          # 加上各类数据以前处理过的列名（母猪档案、遗传性状……）
        self.canon = tk.StringVar()
        ttk.Combobox(bar, textvariable=self.canon, values=names, width=28).pack(side="left", padx=(6, 14))
        ttk.Label(bar, text="平台现在的列名").pack(side="left")
        self.alias_var = tk.StringVar()
        ttk.Entry(bar, textvariable=self.alias_var, width=28).pack(side="left", padx=(6, 10))
        ttk.Button(bar, text="添加对照", command=self._add).pack(side="left")
        ttk.Button(bar, text="删除选中", command=self._delete).pack(side="left", padx=(6, 0))
        box = ttk.Frame(f)
        box.grid(row=2, column=0, sticky="nsew")
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(box, columns=("canon", "alias", "src"), show="headings", selectmode="extended")
        for col, title in (("canon", "标准列名"), ("alias", "也认作这一列"), ("src", "来源")):
            self.tree.heading(col, text=title, anchor="w")
        page.ui.register_tree(self.tree, {"canon": 260, "alias": 320, "src": 90})
        self.tree.tag_configure("builtin", foreground=fg_palette()["dim"])
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=sb.set)
        test = ttk.Frame(f)
        test.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        ttk.Label(test, text="试一试：输入一个列名").pack(side="left")
        self.test_var = tk.StringVar()
        e = ttk.Entry(test, textvariable=self.test_var, width=34)
        e.pack(side="left", padx=(6, 10))
        self.test_out = ttk.Label(test, style="Hint.TLabel")
        self.test_out.pack(side="left")
        self.test_var.trace_add("write", lambda *a: self._test())
        self._fill()

    def _fill(self):
        self.tree.delete(*self.tree.get_children())
        for canon, alist in sorted(self.table.user.items()):
            for a in alist:
                self.tree.insert("", "end", values=(canon, a, "自己加的"))
        for canon, alist in sorted(self.table.builtin.items()):
            for a in alist:
                self.tree.insert("", "end", values=(canon, a, "自带"), tags=("builtin",))

    def _save(self):
        from tkinter import messagebox
        try:
            self.schema.save_aliases(self.table)
        except OSError as e:
            messagebox.showerror("列名对照", f"保存失败：{e}", parent=self.frame)

    def _add(self):
        from tkinter import messagebox
        canon, alias = self.canon.get().strip(), self.alias_var.get().strip()
        if not canon or not alias:
            messagebox.showwarning("列名对照", "请填写标准列名和平台现在的列名", parent=self.frame)
            return
        other = self.table.canonical(alias)
        if other and other != canon:
            if not messagebox.askyesno("列名对照", f"「{alias}」现在对应的是「{other}」，改为对应「{canon}」吗？",
                                       parent=self.frame):
                return
            for k in list(self.table.user):
                self.table.user[k] = [a for a in self.table.user[k]
                                      if self.schema.norm_key(a) != self.schema.norm_key(alias)]
        self.table.add(canon, alias)
        self._save()
        self.alias_var.set("")
        self._fill()

    def _delete(self):
        for iid in self.tree.selection():
            canon, alias, src = self.tree.item(iid, "values")
            if src != "自带" and canon in self.table.user:
                self.table.user[canon] = [a for a in self.table.user[canon] if a != alias]
                if not self.table.user[canon]:
                    del self.table.user[canon]
        self.table = self.schema.AliasTable(self.table.user)
        self._save()
        self._fill()

    def _test(self):
        name = self.test_var.get().strip()
        if not name:
            self.test_out.configure(text="")
            return
        sc = self.schema
        canon = self.table.canonical(name)
        unit = sc.unit_of(name)
        txt = f"统一写法：{sc.norm_key(name)}" + (f"；单位：{unit}" if unit else "")
        txt += f"；认作「{canon}」" if canon else "；对照表里没有（按统一写法和其他文件比较）"
        self.test_out.configure(text=txt)

    def config(self):
        return {}


# ---------------------------------------------------------------------------- 下载后整理
_SOW_RE = re.compile(r"母猪综合查询_(?P<label>.+?)_(?P<s>\d{4}-\d{2}-\d{2})~(?P<e>\d{4}-\d{2}-\d{2})"
                     r"(?:_\d+条|_条数未知)?(?:_\d+)?(?P<kind>\.xlsx|_分段)", re.I)
_SOW_TYPES = {"配种日期": "配种", "分娩日期": "分娩", "断奶日期": "断奶"}


def _walk(root):
    """root 下所有文件和文件夹（「_分段」文件夹整体算一个，不进去）。"""
    for dirpath, dirnames, filenames in os.walk(root):
        keep = []
        for d in dirnames:
            if d.endswith("_分段"):
                yield os.path.join(dirpath, d), d
            else:
                keep.append(d)
        dirnames[:] = sorted(keep)
        for f in sorted(filenames):
            if not f.startswith("~$"):
                yield os.path.join(dirpath, f), f


def _mtime(p):
    try:
        if os.path.isdir(p):
            return max([os.path.getmtime(os.path.join(p, f)) for f in os.listdir(p)] or [os.path.getmtime(p)])
        return os.path.getmtime(p)
    except OSError:
        return 0.0


def _expand(p):
    if os.path.isdir(p):
        return sorted(os.path.join(p, f) for f in os.listdir(p)
                      if f.lower().endswith((".xlsx", ".xls", ".xlsm")) and not f.startswith("~$"))
    return [p]


def collect(task, root):
    """root（下载文件夹里这个功能的文件夹）下要合并的同类数据。返回 [(组名, 文件列表（按时间先后）, 说明)]。
    同一份数据下载过多次时只用最新的，避免重复：
      母猪综合查询  按日期字段分组；同一公司的日期范围有重叠时，用最新下载的那份
      猪只转移      按文件名里的转移类型（转入 / 转出）分开合并；同一单据编号用最新的文件
      母猪档案      同一猪场、同一阶段用最新的一份（档案是某一时刻的全部记录，旧的会和新的重复）"""
    from fpf.archive import parse_archive_filename
    from fpf.transfer import parse_transfer_filename
    if not os.path.isdir(root):
        return []
    if task in _MERGE_ONLY:
        return _collect_merge_only(task, root)
    if task == "sow":
        groups = {}
        for path, name in _walk(root):
            m = _SOW_RE.fullmatch(name)
            if not m or (m.group("kind") == ".xlsx" and not os.path.isfile(path)):
                continue
            label = m.group("label")
            field = next((f for f in _SOW_TYPES if label == f or label.endswith("_" + f)), None)
            if field is None:
                continue
            org = label[:-len(field)].rstrip("_")
            groups.setdefault(field, []).append((org, m.group("s"), m.group("e"), _mtime(path), path))
        out = []
        for field, items in groups.items():
            chosen, dropped = [], []
            for org, s, e, t, path in sorted(items, key=lambda x: -x[3]):        # 新下载的优先
                if any(o == org and not (e < s2 or s > e2) for o, s2, e2, _, _ in chosen):
                    dropped.append(path)
                else:
                    chosen.append((org, s, e, t, path))
            chosen.sort(key=lambda x: (x[1], x[2], x[0]))                        # 按日期先后，最新月份在最后
            files = [f for *_, path in chosen for f in _expand(path)]
            note = (f"{len(dropped)} 个文件和更新的下载日期重叠，没有用：" + "、".join(os.path.basename(x) for x in dropped[:3])
                    + (" 等" if len(dropped) > 3 else "")) if dropped else ""
            if files:
                out.append((_SOW_TYPES[field], files, note))
        return out
    best, n_dup = {}, 0
    for path, name in _walk(root):
        if not os.path.isfile(path):
            continue
        if task == "transfer":
            parts = parse_transfer_filename(name)
            key, when = (parts[0] if parts else None), _mtime(path)
        else:
            parts = parse_archive_filename(name)
            key = (parts[0], parts[1]) if parts else None
            when = (str(parts[3])[:10] + (parts[4] or "")) if parts else ""
        if key is None:
            continue
        group = (parts[1] or "其他") if task == "transfer" else ""    # 猪只转移按「转入 / 转出」分开合并
        if key in best:
            n_dup += 1
            if when <= best[key][0]:
                continue
        best[key] = (when, path, group)
    note = ""
    if n_dup:
        note = (f"{n_dup} 个文件是同一单据重复下载的，只用了最新的" if task == "transfer"
                else f"{n_dup} 份同一猪场、同一阶段的旧档案没有用（只用每个猪场每个阶段最新的一份）")
    groups = {}
    for when, path, group in sorted(best.values()):
        groups.setdefault(group, []).append(path)
    order = sorted(groups, key=lambda g: ({"转入": 0, "转出": 1}.get(g, 2), g))
    return [(g, groups[g], note if i == 0 else "") for i, g in enumerate(order)]


def _collect_merge_only(task, root):
    """遗传性状 / 育种值 / 系谱：文件夹里（含「_分段」文件夹里）所有这类导出文件，按下载先后排（最新的在最后）。
    遗传性状按性状分组（生长性状……），育种值按页签分组，系谱不分组。"""
    prefix, part = _MERGE_ONLY[task]
    groups = {}
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(d for d in dirnames if not d.startswith("."))        # 「.…_临时」是下载中的工作文件夹
        for f in filenames:
            if not f.startswith(prefix + "_") or not f.lower().endswith((".xlsx", ".xlsm")) or f.startswith("~$"):
                continue
            path = os.path.join(dirpath, f)
            seg = os.path.basename(dirpath)
            name = seg if seg.startswith(prefix + "_") and seg.endswith("_分段") else f
            bits = name.split("_")
            label = bits[part] if part is not None and len(bits) > part else ""
            groups.setdefault(label, []).append((_mtime(path), path))
    return [(label, [p for _, p in sorted(items)], "") for label, items in sorted(groups.items())]


def _tab_settings(cfg, task):
    """「数据处理」页里这个功能的设置（没改过就是默认值）。"""
    from fpf.app_io import parse_sheet
    from fpf.pipeline import EXPORT_FORMATS, TASKS
    t = cfg.get(task, {})
    tk = TASKS[task]
    dflt = lambda v: "auto" if v is None else str(v)                       # noqa: E731
    try:
        workers = max(1, int(t.get("workers", 1)))
    except (TypeError, ValueError):
        workers = 1
    return dict(skip=str(t.get("skip", dflt(tk.skip))).strip() or "auto",
                header_rows=str(t.get("header_rows", dflt(tk.header_rows))).strip() or "auto",
                header_fill=t.get("header_fill", "auto"),
                sheet=parse_sheet(str(t.get("sheet") or tk.sheet)),
                on_error="warn" if t.get("skip_bad", True) else "stop",
                workers=workers,
                fmt=t.get("format", "rds") if t.get("format") in EXPORT_FORMATS else "rds",
                rules_mode=t.get("rules", "builtin"),
                drop_missing_date=bool(t.get("drop_missing_date", True)))


def after_download(kind, root, log, alerts=None, force=False):
    """下载完后：把 root（这个功能的下载文件夹）里所有同类数据合并整理成 R 文件，放在 root 里，固定文件名、每次覆盖：
        母猪综合查询_配种.rds / _分娩 / _断奶（按日期字段分开）、猪只转移_转入.rds / _转出、母猪档案.rds
    参数用「数据处理」页里该功能的设置。母猪综合查询另外导出「_完整合并」（处理过、不删列）。
    没有新数据（结果比所有源文件都新）时跳过，除非 force。返回生成的文件列表；表头有变化时把提醒追加到 alerts。"""
    task = AFTER_KINDS.get(kind)
    if not task:
        return []
    groups = collect(task, root)
    if not groups:
        return []
    from fpf.breed import RULES_PATH, load_saved_rules
    from fpf.pipeline import EXPORT_FORMATS, run_pipeline
    from fpf.app_io import log_path_for, write_log_file
    from fpf.report import PlainSink, Reporter
    from fpf import schema
    cfg = load_cfg()
    st = _tab_settings(cfg, task)
    rules = None
    if st["rules_mode"] == "custom":
        try:
            rules = load_saved_rules()
        except Exception as e:
            log(f"自定义品种品系规则读不了（{e}），改用内置默认规则")
    name = {"sow": "母猪综合查询", "transfer": "猪只转移", "archive": "母猪档案",
            "genetic": "遗传性状", "ebv": "育种值", "pedigree": "系谱"}[task]
    written = []
    for label, files, note in groups:
        out = os.path.join(root, f"{name}_{label}" if label else name) + EXPORT_FORMATS[st["fmt"]]
        newest = max(_mtime(f) for f in files)
        deps = [_mtime(p) for p in (CONFIG_PATH, schema.ALIAS_PATH, RULES_PATH) if os.path.exists(p)]
        if not force and os.path.exists(out) and _mtime(out) > max([newest] + deps):
            log(f"{os.path.basename(out)}：没有新下载的数据，沿用上次整理的结果")
            continue
        options = {}
        if task in _MERGE_ONLY:
            options = {"dedupe": bool(cfg.get(task, {}).get("dedupe", True))}
        if task == "sow":
            options = {"data_type": label, "drop_missing_date": st["drop_missing_date"]}
        what = FORMAT_NAMES.get(st["fmt"], "文件").split("（")[0]    # R 文件 / CSV 文件
        log(f"整理成 {what}：{os.path.basename(out)}（合并「{os.path.basename(root)}」里的 {len(files)} 个文件）")
        if note:
            log("  " + note)
        sink = PlainSink(lambda s: log("  " + s if s.strip() else s))   # 同时记下这一组的输出，写到结果旁边的 .log
        rep = Reporter(sink)
        tb = None
        try:
            df, path = run_pipeline(files, task=task, skip=st["skip"], header_rows=st["header_rows"],
                                    header_fill=st["header_fill"], sheet=st["sheet"], on_error=st["on_error"],
                                    workers=st["workers"], options=options, out_path=out, fmt=st["fmt"],
                                    rules=rules, log=rep,
                                    # 「上次的表头」按组分开记：转入和转出（各性状、各页签）的表头本来就不同，
                                    # 共用一条会互相比较而误报；和数据处理页分开导出用的是同一套名字
                                    baseline_key=f"{task}_{label}" if label else task)
            if path:
                written.append(path)
            if alerts is not None:
                alerts += [f"{os.path.basename(out)}：{a}" for a in df.attrs.get("schema_alerts") or []]
        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            first = str(e).splitlines()[0] if str(e) else type(e).__name__
            log(f"整理失败（下载的文件不受影响）：{first}")
            sink.lines.append(f"整理失败：{first}")
        write_log_file(log_path_for(out), sink.lines, tb)   # 和「数据处理」页一样：结果同名 .log，每次覆盖
    return written


# ---------------------------------------------------------------------------- 命令行
def is_command_line(args):
    return any(a in ("--cli", "--judge") for a in args) or (args[:1] == ["--fpf-help"])


def run_command_line(args):
    """命令行 --cli / --judge：用法和独立版 FPF数据处理.exe 相同（见 README）。"""
    import fpf_cli
    sys.argv = [sys.argv[0]] + [a for a in args if a != "--fpf-help"] + (["--help"] if "--fpf-help" in args else [])
    fpf_cli.attach_parent_console()
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    fpf_cli.use_utf8_output()
    return fpf_cli.run_command_line()
