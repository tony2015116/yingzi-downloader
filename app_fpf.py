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
import sys
import time

# 和独立版 FPF 共用设置和自定义规则文件：以前在独立版里的设置、规则直接能用
CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".fpf_tool.json")

# 下载器的功能 → 数据处理的任务
AFTER_KINDS = {"report": "sow", "transfer": "transfer", "sowfile": "archive"}
AFTER_HINT = "下载后整理成 R 文件（.rds）"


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

    def set_zoom(self, z):
        for f in self._fonts:
            f.configure(size=max(6, round(self.MONO_PT * z)))
        self.ui.refresh()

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
        try:
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
        except Exception:
            pass

    def busy(self):
        return any(t.running for t in self.tabs.values())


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
            "合并和处理时，列名会先统一写法再比较：全角或半角括号、空格、单位（如「（kg）」「(头)」）的差别自动认作同一列。"
            "平台把列改了名字时（例如「活仔」改成「活仔数」），在这里加一条对照，处理时就按标准列名使用。"
            "自带的对照显示为灰色，不能删除；自己加的保存在本机。")).grid(row=0, column=0, sticky="w")
        bar = ttk.Frame(f)
        bar.grid(row=1, column=0, sticky="ew", pady=(10, 6))
        ttk.Label(bar, text="标准列名").pack(side="left")
        names = sorted({src for _, src in SELECT_MAP} | set(transfer.REQUIRED) | set(schema.BUILTIN_ALIASES))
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
        self.tree.tag_configure("builtin", foreground="#888888")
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
def _field_of(payload):
    """母猪综合查询任务的日期字段和起止日期：("配种日期", "2026-01-01", "2026-01-31")。"""
    for field, value in ((payload or {}).get("filters") or {}).items():
        if field.endswith("日期") and "~" in str(value):
            s, e = [x.strip() for x in str(value).split("~", 1)]
            return field, s, e
    return "", "", ""


def _out_dir(paths):
    dirs = [p if os.path.isdir(p) else os.path.dirname(p) for p in paths]
    try:
        return os.path.commonpath(dirs)
    except ValueError:                                   # 不在同一个盘
        return dirs[0]


def plan_after(kind, items):
    """本次下载结果 → 要生成的文件。items：[(任务, 保存路径)]。
    返回 [(任务键, 输入路径列表, 输出文件（不含扩展名）, 处理参数)]。"""
    task = AFTER_KINDS.get(kind)
    items = [(p, path) for p, path in items if path and os.path.exists(path)]
    if not task or not items:
        return []
    stamp = time.strftime("%Y%m%d_%H%M")
    if task != "sow":
        paths = list(dict.fromkeys(path for _, path in items))
        name = {"transfer": "猪只转移", "archive": "母猪档案"}[task]
        return [(task, paths, os.path.join(_out_dir(paths), f"{name}_{stamp}"), {})]
    # 母猪综合查询：按日期字段分开（配种 / 分娩 / 断奶的数据合在一起会重复）
    groups = {}
    for payload, path in items:
        field, s, e = _field_of(payload)
        g = groups.setdefault(field, {"paths": [], "s": [], "e": []})
        g["paths"].append(path)
        if s:
            g["s"].append(s)
            g["e"].append(e)
    out = []
    for field, g in groups.items():
        paths = list(dict.fromkeys(g["paths"]))
        dtype = field[:-2] if field[:-2] in ("配种", "分娩", "断奶") else "all"
        span = f"_{min(g['s'])}~{max(g['e'])}" if g["s"] else f"_{stamp}"
        name = f"母猪综合查询_{dtype if dtype != 'all' else '全部'}{span}"
        out.append(("sow", paths, os.path.join(_out_dir(paths), name), {"data_type": dtype}))
    return out


def after_download(kind, items, log, alerts=None):
    """把本次下载的文件整理成 .rds（或「数据处理」页里选的格式），母猪综合查询同时导出一份「完整合并」数据（处理过、不删列）。
    log(一行文字)。返回生成的文件列表；表头有变化时把提醒追加到 alerts。"""
    jobs = plan_after(kind, items)
    if not jobs:
        return []
    from fpf.breed import load_saved_rules
    from fpf.pipeline import EXPORT_FORMATS, run_pipeline
    from fpf.report import PlainSink, Reporter
    cfg = load_cfg()
    written = []
    for task, paths, out, options in jobs:
        tcfg = cfg.get(task, {})
        fmt = tcfg.get("format", "rds") if tcfg.get("format") in EXPORT_FORMATS else "rds"
        rules = None
        if tcfg.get("rules") == "custom":
            try:
                rules = load_saved_rules()
            except Exception as e:
                log(f"自定义品种品系规则读不了（{e}），改用内置默认规则")
        if task == "sow":
            options = dict(options, drop_missing_date=bool(tcfg.get("drop_missing_date", True)))
        rep = Reporter(PlainSink(lambda s: log("  " + s if s.strip() else s)))
        log(f"整理成 R 文件：{os.path.basename(out)}{EXPORT_FORMATS[fmt]}（{len(paths)} 个文件 / 文件夹）")
        try:
            _df, path = run_pipeline(paths, task=task, out_path=out + EXPORT_FORMATS[fmt], fmt=fmt,
                                     rules=rules, options=options, log=rep)
            if path:
                written.append(path)
            if alerts is not None:
                alerts += [f"{os.path.basename(out)}：{a}" for a in _df.attrs.get("schema_alerts") or []]
        except Exception as e:
            first = str(e).splitlines()[0] if str(e) else type(e).__name__
            log(f"整理失败（下载的文件不受影响）：{first}")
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
