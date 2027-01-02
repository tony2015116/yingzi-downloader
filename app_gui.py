# -*- coding: utf-8 -*-
"""
FPF数据助手（原「影子科技 · 养殖数据批量下载器」，统一界面）
================================================================
一个窗口完成六种下载：
  · 母猪综合查询：日期字段 + 日期范围（超限自动按日期拆分）
  · 猪只转移    ：所在场 + 转移年月（逐条导出详情，生成清单与汇总表）
  · 母猪档案    ：阶段 + 所在场（批量下载数据，补充场 / 阶段 / 条数）
  · 遗传性状查询：基因组选种平台 · 生长性状，测定猪场 + 结测日期 + 国标编码（超 400 个分批后合并）
  · 育种值查询  ：基因组选种平台 · 按个体，只按国标编码（每批 400 个，超出分批后合并）
  · 系谱查询    ：基因组选种平台 · 系谱信息，国标编码 × 场列表 × 在场 / 离场循环查询，查全后合并
各种任务可放进同一个任务列表一次跑完：全程只开一个浏览器、只登录一次，
一个功能做完回到首页直接进入下一个功能。

命令行自动模式（批处理用，载入任务后自动开始）：
    FPF数据助手.exe --report "配种日期,2026-10-01,2026-10-08"
                          --transfer "信宜场,2026-06,2026-07"      （年月或日期）
                          --sow "龙马一场,1;龙马一场,2"             （1=后备/生产 2=仔猪/保育/待售）
                          --genetic "南沙母猪场16线,2026-08,2026-09"  （测定猪场,结测开始,结束；都可留空 = 不限）
                          [--genetic-codes 国标编码.txt]            （txt / csv / xlsx，用于所有遗传性状任务）
                          --ebv-codes 国标编码.txt                  （育种值查询：按这些国标编码导出）
                          --ped-codes 国标编码.txt --ped-farms "龙马一场;龙马二场" [--ped-status 在场|离场]
                                                                    （系谱查询；不写状态 = 先在场、再离场）
                          [--headless]
    母猪综合查询可写第 4 项指定公司 / 场："配种日期,2026-10-01,2026-10-08,广西扬翔农牧有限责任公司"
    FPF数据助手.exe --run-schedule      按「定时下载」里保存的计划运行一次，跑完自动退出
                                               （Windows 计划任务就是这样启动本程序的）
"""

import os
import yz_clock as clock
import functools
import re
import sys
import json
import time
import queue
import tempfile
import threading
import datetime
import traceback
import subprocess

import yz_core as core
import yz_theme
DOCS_URL = "https://mguo.dpdns.org/yingzi-downloader/"      # 使用说明网站（仓库 docs/ 文件夹，GitHub Pages）
import schedule_plan as sp
import task_report as rp
import task_transfer as tr
import task_sowfile as sw
import task_genetic as gn
import task_ebv as ev
import task_pedigree as pd
import combo_gilt as cg

try:
    import tkinter as tk
    import tkinter.font as tkfont
    from tkinter import ttk, filedialog, messagebox, scrolledtext
except Exception:
    raise SystemExit("当前环境缺少 tkinter，无法启动图形界面。")

APP_TITLE = "FPF数据助手"
KINDS = {"report": (rp.TITLE, rp), "transfer": (tr.TITLE, tr), "sow": (sw.TITLE, sw), "genetic": (gn.TITLE, gn),
         "ebv": (ev.TITLE, ev), "pedigree": (pd.TITLE, pd), "gilt": (cg.TITLE, cg)}
KIND_ORDER = ["report", "transfer", "sow", "genetic", "ebv", "pedigree", "gilt"]
DOWNLOAD_TABS = 6                  # 数据下载页的页签数（KIND_ORDER 前 6 个；组合任务在自己的导航页）
IO_ANY = "不限"
ACCT_AUTO = "按场自动选"              # 页签上「账号」的默认选项
ALL_FARMS = "（场列表中全部场）"
LIST_REPORT = rp.TITLE             # 母猪综合查询的公司 / 场列表
LIST_TRANSFER = tr.TITLE           # 猪只转移的场列表；母猪档案每个阶段各有一份（以阶段名为键）
LIST_GENETIC = gn.TITLE            # 遗传性状查询的测定猪场列表
LIST_PEDIGREE = pd.TITLE           # 系谱查询要逐个查询的场列表
G_ANY = "（不限：不选测定猪场）"
DEFAULT_TRANSFER_FARMS = ["金沙一场", "信宜场"]
MONTHS = [f"{m}月" for m in range(1, 13)]
APP_DIR_NAME = "影子科技数据下载"
# 保存方式：键 → (下拉里显示的文字, 示例路径)
FOLDER_MODES = {
    "full": ("按功能 + 年 / 月分文件夹", "例：所选文件夹\\母猪综合查询\\配种\\2026年\\06月\\…"),
    "kind": ("只按功能分文件夹", "例：所选文件夹\\母猪综合查询\\配种\\…"),
    "flat": ("直接保存到所选文件夹", "不建子文件夹，适合临时下载几个文件"),
}
FOLDER_LABELS = {v[0]: k for k, v in FOLDER_MODES.items()}
FOLDER_SHORT = {"full": "年 / 月", "kind": "按功能", "flat": "直接保存"}   # 常用目录按钮上的小字


def default_root():
    """还没设置过保存目录时用的默认位置：
       1) .env / 环境变量里的 YINGZI_DOWNLOAD_DIR（统一分发给多台电脑时可以预先写好）；
       2) 电脑有 D 盘 → D:\\影子科技数据下载；
       3) 否则 → 当前用户的「下载」文件夹\\影子科技数据下载。"""
    v = core.env_value("YINGZI_DOWNLOAD_DIR")
    if v:
        return os.path.normpath(os.path.expandvars(os.path.expanduser(v)))
    if os.name == "nt" and os.path.isdir("D:\\"):
        return os.path.join("D:\\", APP_DIR_NAME)
    return os.path.join(os.path.expanduser("~"), "Downloads", APP_DIR_NAME)


def dir_usable(path):
    """目录所在的盘存在、并且目录能创建 / 能写入。"""
    path = (path or "").strip()
    if not path:
        return False
    drive = os.path.splitdrive(os.path.abspath(path))[0]
    if drive and not os.path.isdir(drive + os.sep):
        return False
    try:
        os.makedirs(path, exist_ok=True)
        test = os.path.join(path, ".写入测试.tmp")
        with open(test, "w") as f:
            f.write("ok")
        os.remove(test)
        return True
    except OSError:
        return False

STATE_TEXT = {"wait": "○  等待", "start": "◐  下载中", "ok": "✔  完成", "empty": "–  无数据", "fail": "✘  失败",
              "stopped": "■  已停止", "cancel": "·  未执行", "skip": "↷  已存在·跳过"}
# 配色（浅色 / 深色两套见 yz_theme；启动时 apply_theme 按设置把选中的一套填进这些字典）
STATE_COLOR = dict(yz_theme.LIGHT["STATE_COLOR"])     # 任务状态的字色
LOG_COLOR = dict(yz_theme.LIGHT["LOG_COLOR"])         # 日志里各类消息的颜色
STATE_BG = dict(yz_theme.LIGHT["STATE_BG"])           # 任务行按状态着色的底色
C = dict(yz_theme.LIGHT["C"])
THEME = {"name": "light", "CHECK": yz_theme.LIGHT["CHECK"], "ROUND": yz_theme.LIGHT["ROUND"],
         "PILL": yz_theme.LIGHT["PILL"], "FPF": yz_theme.LIGHT["FPF"]}


def apply_theme(name):
    """换成 light / dark 配色（要在搭界面之前调用：控件的颜色是创建时定的）。"""
    t = yz_theme.THEMES.get(name, yz_theme.LIGHT)
    for d, key in ((C, "C"), (STATE_COLOR, "STATE_COLOR"), (LOG_COLOR, "LOG_COLOR"), (STATE_BG, "STATE_BG")):
        d.clear()
        d.update(t[key])
    THEME.update(name=name if name in yz_theme.THEMES else "light", CHECK=t["CHECK"], ROUND=t["ROUND"],
                 PILL=t["PILL"], FPF=t["FPF"])


DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


@functools.lru_cache(maxsize=4096)
def _mix(c1, c2, a):
    """两种颜色按 a（0～1，c2 的比例）混合。"""
    x = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    y = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(round(p + (q - p) * a) for p, q in zip(x, y))


def _seg_dist(px_, py_, ax, ay, bx, by):
    dx, dy = bx - ax, by - ay
    t = max(0.0, min(1.0, ((px_ - ax) * dx + (py_ - ay) * dy) / (dx * dx + dy * dy)))
    return ((px_ - ax - t * dx) ** 2 + (py_ - ay - t * dy) ** 2) ** 0.5


def chevron_image(master, w, h, pts, color, width):
    """用折线画小箭头（下拉框、年份框用），抗锯齿、透明底。pts = [(x, y), ...]。"""
    rgb = tuple(int(color[i:i + 2], 16) for i in (1, 3, 5))
    rows = []
    for yy in range(h):
        row = bytearray()
        for xx in range(w):
            dist = min(_seg_dist(xx + .5, yy + .5, *pts[i], *pts[i + 1]) for i in range(len(pts) - 1))
            a = max(0.0, min(1.0, width / 2 + .5 - dist))
            row += bytes(rgb) + bytes((round(255 * a),))
        rows.append(bytes(row))
    im = tk.PhotoImage(master=master)
    im.configure(data=_png_rgba(w, h, rows), format="png")
    return im


def _png_rgba(w, h, pixels):
    """把 RGBA 像素（每行一个 bytes）编码成 PNG（base64），给 PhotoImage 用：Tk 8.6 读 PNG 时保留半透明。"""
    import base64, struct, zlib

    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
    raw = b"".join(b"\x00" + row for row in pixels)
    png = (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
           + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b""))
    return base64.b64encode(png).decode("ascii")


def rounded_image(img, w, h, r, fill, border, bw=1.0, edge=None, bottom=None):
    """在 PhotoImage 上画圆角矩形（按钮、输入框、胶囊的底图，配合 ttk 图片元素九宫格拉伸）。
    edge=所在底色：圆角外面直接涂成这个颜色、边缘按它做抗锯齿，整张图不透明——重绘最快
    （带半透明像素的图每次重绘都要和底下混合，界面会明显变慢）。edge=None 时圆角外面透明。
    bottom=(颜色, 粗细)：底部画一条横线。
    图形上下、左右对称：只算左上四分之一，其余镜像，启动时画几十张底图也很快。"""
    def rgb(c):
        return tuple(int(c[i:i + 2], 16) for i in (1, 3, 5))
    f, b, e = rgb(fill), rgb(border), (rgb(edge) if edge else None)
    bot = rgb(bottom[0]) if bottom else None
    cache = {}

    def pixel(xx, yy):
        cx, cy = xx + 0.5, yy + 0.5
        qx, qy = abs(cx - w / 2) - (w / 2 - r), abs(cy - h / 2) - (h / 2 - r)
        out = (max(qx, 0) ** 2 + max(qy, 0) ** 2) ** 0.5 + min(max(qx, qy), 0) - r if r > 0 else \
            max(abs(cx - w / 2) - w / 2, abs(cy - h / 2) - h / 2)
        inside = max(0.0, min(1.0, 0.5 - out))
        k = max(0.0, min(1.0, out + bw + 0.5)) if bw > 0 else 0.0
        key = (round(inside, 3), round(k, 3))
        px_ = cache.get(key)
        if px_ is None:
            col = tuple(round(p + (q - p) * k) for p, q in zip(f, b))
            if e:
                px_ = bytes(round(p + (q - p) * inside) for p, q in zip(e, col)) + b"\xff"
            else:
                px_ = bytes(col) + bytes((round(255 * inside),))
            cache[key] = px_
        return px_
    hw, hh = (w + 1) // 2, (h + 1) // 2
    quarter = [[pixel(xx, yy) for xx in range(hw)] for yy in range(hh)]
    rows = []
    for yy in range(h):
        q = quarter[yy if yy < hh else h - 1 - yy]
        row = q + q[: w - hw][::-1]
        if bot and yy >= h - bottom[1]:
            row = [bytes(bot) + b"\xff"] * w
        rows.append(b"".join(row))
    img.configure(data=_png_rgba(w, h, rows), format="png", width=w, height=h)


def card_image(img, r, sh, fill, border, bg):
    """卡片底图：圆角白底 + 细边框 + 下方淡淡的阴影，四周 sh 像素留给阴影。
    整张图不透明（阴影直接和窗口灰底 bg 混好），Windows 上重绘也快。"""
    s = 2 * (r + sh) + 8
    rows = []
    for yy in range(s):
        row = []
        for xx in range(s):
            cx, cy = xx + 0.5, yy + 0.5

            def dist(ox, oy):        # 到（偏移后的）圆角矩形边界的距离，里面为负
                qx = abs(cx - ox - s / 2) - (s / 2 - sh - r)
                qy = abs(cy - oy - s / 2) - (s / 2 - sh - r)
                return (max(qx, 0) ** 2 + max(qy, 0) ** 2) ** 0.5 + min(max(qx, qy), 0) - r
            out = dist(0, 0)
            # 阴影：向下偏 1 像素，往外慢慢变淡
            d = dist(0, max(1, sh // 3))
            a = 0.10 * max(0.0, 1 - max(d, 0) / sh) ** 2 if sh else 0.0
            col = _mix(bg, C["shadow"], round(a * C.get("shadow_alpha", 0.10) / 0.10, 3))
            inside = max(0.0, min(1.0, 0.5 - out))
            if inside > 0:
                face = _mix(fill, border, round(max(0.0, min(1.0, out + 1.5)), 2))
                col = _mix(col, face, round(inside, 2)) if inside < 1 else face
            row.append(col)
        rows.append("{" + " ".join(row) + "}")
    img.configure(width=s, height=s)
    img.put(" ".join(rows), to=(0, 0))
    return s


def nine_expand(master, small, b, w, h):
    """把小的九宫格底图放大成 w×h：四角原样，四边和中间用 Tk 的 copy 平铺（不用逐像素重算）。
    ttk 画图片元素时会把中间部分一块块平铺到控件上，底图中间越小、要贴的块越多、重绘越慢
    （带透明像素的图片在 Windows 上每贴一块都要做一次混合），所以先放大，控件重绘时只贴一两块。"""
    sw, sh = small.width(), small.height()
    big = tk.PhotoImage(master=master, width=w, height=h)
    xs = [(0, b, 0, b), (b, sw - b, b, w - b), (sw - b, sw, w - b, w)]      # (源起, 源止, 目标起, 目标止)
    ys = [(0, b, 0, b), (b, sh - b, b, h - b), (sh - b, sh, h - b, h)]
    for sx0, sx1, dx0, dx1 in xs:
        for sy0, sy1, dy0, dy1 in ys:
            if sx1 > sx0 and sy1 > sy0 and dx1 > dx0 and dy1 > dy0:
                big.tk.call(big, "copy", small, "-from", sx0, sy0, sx1, sy1, "-to", dx0, dy0, dx1, dy1,
                            "-compositingrule", "set")
    return big


def draw_checkbox(img, n, checked, fill, border, tick="#FFFFFF", bg="#FFFFFF", gap=0):
    """在 PhotoImage 上画一个 n×n 的勾选框（圆角方框；勾选时实心底 + 白色对号，边缘做了抗锯齿）。
    用代码画，不需要图片文件；缩放界面时按新尺寸重画。"""
    r = max(2.0, n * 0.2)                     # 圆角半径
    bw = max(1.0, n / 14)                     # 边框粗细
    pts = [(0.24 * n, 0.52 * n), (0.43 * n, 0.70 * n), (0.77 * n, 0.32 * n)]
    tw = max(1.4, n * 0.13)                   # 对号粗细
    rows = []
    for yy in range(n):
        row = []
        for xx in range(n):
            cx, cy = xx + 0.5, yy + 0.5
            # 到圆角矩形边界的距离（里面为负）
            qx, qy = abs(cx - n / 2) - (n / 2 - r), abs(cy - n / 2) - (n / 2 - r)
            out = (max(qx, 0) ** 2 + max(qy, 0) ** 2) ** 0.5 + min(max(qx, qy), 0) - r
            inside = max(0.0, min(1.0, 0.5 - out))           # 在框内的比例
            if inside <= 0:
                row.append(bg)
                continue
            edge = max(0.0, min(1.0, out + bw + 0.5))        # 落在边框上的比例
            col = _mix(fill, border, edge)
            if checked:
                d = min(_seg_dist(cx, cy, *pts[0], *pts[1]), _seg_dist(cx, cy, *pts[1], *pts[2]))
                a = max(0.0, min(1.0, tw / 2 + 0.5 - d))
                if a > 0:
                    col = _mix(col, tick, a)
            row.append(_mix(bg, col, inside))
        row += [bg] * gap                     # 右边留空，和文字隔开
        rows.append("{" + " ".join(row) + "}")
    img.configure(width=n + gap, height=n)
    img.put(" ".join(rows), to=(0, 0))


def _base_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


# 设置、保存的账号、日志放在数据文件夹（安装版：%LOCALAPPDATA%\FPF数据助手），卸载重装不丢
MIGRATED = core.migrate_user_data()
DATA_DIR = core.data_dir()
SETTINGS_PATH = core.renamed_file(DATA_DIR, core.SETTINGS_NAME, core.OLD_SETTINGS_NAME)   # 改名前的文件自动改名过来
LOG_PATH = core.renamed_file(DATA_DIR, core.LOG_NAME, core.OLD_LOG_NAME)


def _read_json(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def load_settings():
    """读取设置；第一次运行时自动导入三个旧版下载器的设置（场列表、下载目录等）。"""
    s = _read_json(SETTINGS_PATH)
    if s:
        return s
    old_r = _read_json(os.path.join(DATA_DIR, "下载器设置.json"))
    old_t = _read_json(os.path.join(DATA_DIR, "猪只转移下载器设置.json"))
    old_s = _read_json(os.path.join(DATA_DIR, "母猪档案下载器设置.json"))
    for o in (old_r, old_s, old_t):
        for k in ("headless", "keep_login"):
            if k in o and k not in s:
                s[k] = o[k]
    root = old_r.get("download_dir") or old_s.get("download_dir")
    if root:
        s["download_dir"] = root
    if old_r.get("fields"):
        s["report_fields"] = old_r["fields"]
    lists = {}
    if old_t.get("farms"):
        lists[LIST_TRANSFER] = old_t["farms"]
    if isinstance(old_s.get("stage_farm_lists"), dict):
        lists.update({k: v for k, v in old_s["stage_farm_lists"].items() if k in sw.STAGE_NAMES})
    if lists:
        s["lists"] = lists
    if old_t.get("last"):
        s["transfer_last"] = old_t["last"]
    if "split_month" in old_t:
        s["split_month"] = old_t["split_month"]
    if old_s.get("stages"):
        s["sow_stages"] = old_s["stages"]
    if old_s.get("stage_farms"):
        s["sow_stage_farms"] = old_s["stage_farms"]
    return s


def _valid_date(s):
    s = (s or "").strip()
    if not DATE_RE.match(s):
        return None
    try:
        return datetime.datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        return None


def gilt_fmt():
    """组合任务没选过导出格式时的默认值：跟「数据处理」页猪只转移的导出格式（.rds / .csv）。"""
    try:
        import app_fpf
        return app_fpf.after_format("transfer")
    except Exception:
        return "rds"


def month_last_day(y, m):
    return (datetime.date(y, m, 28) + datetime.timedelta(days=4)).replace(day=1) - datetime.timedelta(days=1)


def month_ranges(y1, m1, y2, m2, split):
    """起止年月 → [(开始日期, 结束日期)]；split=True 时每个月一段。"""
    start, end = datetime.date(y1, m1, 1), month_last_day(y2, m2)
    if not split:
        return [(start, end)]
    out, cur = [], start
    while cur <= end:
        last = month_last_day(cur.year, cur.month)
        out.append((cur, last))
        cur = last + datetime.timedelta(days=1)
    return out


def split_names(text):
    return [x.strip() for x in re.split(r"[;；,，、\n]+", text or "") if x.strip()]


GROUP_RE = re.compile(r"^\s*[【\[]\s*(.+?)\s*[】\]]\s*$")      # 场列表里的分组标题：【账号】


def parse_farm_groups(text, skip=()):
    """场列表文本 → (场名列表, {场名: 账号})。
    「【账号】」开一组，下面的场都用这个账号，直到下一组；最上面没分组的场不指定账号（用当前账号）。
    一行里也可以用 ; ，、 隔开多个场。重复的场只保留第一次（账号以第一次为准）。"""
    names, acct, cur = [], {}, None
    for line in (text or "").splitlines():
        m = GROUP_RE.match(line)
        if m:
            cur = m.group(1).strip() or None
            continue
        for n in split_names(line):
            if n in skip or n in names:
                continue
            names.append(n)
            if cur:
                acct[n] = cur
    return names, acct


def format_farm_groups(names, acct):
    """(场名列表, {场名: 账号}) → 场列表文本：先列不指定账号的场，再按账号分组（组的顺序按第一次出现）。"""
    acct = acct or {}
    plain = [n for n in names if not acct.get(n)]
    groups = {}
    for n in names:
        if acct.get(n):
            groups.setdefault(acct[n], []).append(n)
    parts = ["\n".join(plain)] if plain else []
    parts += [f"【{a}】\n" + "\n".join(ns) for a, ns in groups.items()]
    return "\n\n".join(parts)


DEFAULT_FARM_TYPES = ["母猪场", "后备场"]
NO_TYPE = "未分类"


def farm_types_of(f):
    """场的类型（可以有多个）。兼容 v1.15.0 只有一个 type 的写法。"""
    ts = f.get("types")
    if not isinstance(ts, list):
        ts = [f.get("type")]
    return list(dict.fromkeys(str(t).strip() for t in ts if t and str(t).strip()))


def normalize_farms(saved):
    out, seen = [], set()
    for f in saved or []:
        if not isinstance(f, dict):
            continue
        n = str(f.get("name", "")).strip()
        if n and n not in seen:
            seen.add(n)
            out.append({"name": n, "types": farm_types_of(f) or [DEFAULT_FARM_TYPES[0]],
                        "account": str(f.get("account") or "").strip()})
    return out


def farms_from_lists(lists, farm_acct, keys, default_type=DEFAULT_FARM_TYPES[0]):
    """旧版本各功能各一份的场列表 → 共用的场列表 [{name, type, account}]（按 keys 顺序合并、去重；
    场指定过的账号取第一次出现的）。"""
    out, seen = [], set()
    for k in keys:
        for n in lists.get(k) or []:
            if n and n not in seen and n != ALL_FARMS:
                seen.add(n)
                acct = next((m[n] for kk in keys for m in [farm_acct.get(kk) or {}] if m.get(n)), "")
                out.append({"name": n, "types": [default_type], "account": acct})
    return out


def group_accounts(tasks, current=""):
    """按账号分批：返回 [(账号, [任务, ...]), ...]，账号顺序按任务里第一次出现；没记账号的任务用 current。"""
    out = {}
    for t in tasks:
        out.setdefault((t.get("account") or current or "").strip(), []).append(t)
    return list(out.items())


def _open_path(path):
    try:
        if os.name == "nt":
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("打开失败", str(e))


def _result_info(info):
    """run_tasks 的结果 → (保存路径, 数量文字, 条数)。"""
    if isinstance(info, dict):
        path = info.get("path") or ""
        total, rows = info.get("total"), info.get("rows")
        n = total if total is not None else rows
        cnt = "" if n is None else f"{n:,}"
        if total is not None and rows is not None and rows != total:
            cnt += f"（文件 {rows:,}）"
        if info.get("missing"):                       # 系谱查询：有编码没查到
            cnt += f" · 未找到 {info['missing']} 个"
        elif (info.get("parts") or 1) > 1 and "found" not in info:
            cnt += f" · {info['parts']} 段"
        return path, cnt, n
    return str(info or ""), "", None


AFTER_KINDS = ("report", "transfer", "sow", "genetic", "ebv", "pedigree")   # 可以「下载后整理」的功能，键同 KINDS
APP_USER_MODEL_ID = "tony2015116.YingziDownloader"   # 与安装程序里快捷方式的 AppUserModelID 一致


def set_icon(root):
    """窗口和所有对话框的图标。图标文件放在程序代码旁边，小更新也会带上。"""
    folder = os.path.dirname(os.path.abspath(__file__))
    try:
        if root.tk.call("tk", "windowingsystem") == "win32":
            root.iconbitmap(default=os.path.join(folder, "icon.ico"))     # Windows 自己挑合适的尺寸
        else:
            root._icon = tk.PhotoImage(master=root, file=os.path.join(folder, "icon.png"))
            root.iconphoto(True, root._icon)
    except tk.TclError:                                                   # 没有图标也能用
        return False
    return True


class TabBar(ttk.Notebook):
    """功能页签。保留 index_current()。高度跟着当前页签走（默认按最高的那页，矮的页签下面会空出一大块）。"""

    def __init__(self, parent, fonts=None, on_change=None, style=None):
        super().__init__(parent, **({"style": style} if style else {}))
        self.bind("<<NotebookTabChanged>>", lambda e: self.after_idle(self.fit_height), add="+")
        if on_change:
            self.bind("<<NotebookTabChanged>>", lambda e: on_change(self.index_current()), add="+")

    def fit_height(self):
        try:
            cur = self.nametowidget(self.select())
            self.update_idletasks()
            self.configure(height=max(cur.winfo_reqheight(), 1))
        except (tk.TclError, KeyError):
            pass

    def index_current(self):
        try:
            return self.index("current")
        except tk.TclError:
            return 0


class App:
    def __init__(self, root, selftest=False):
        self.root = root
        self.selftest = selftest                    # 自检时只搭界面，不处理命令行、不弹窗、不改计划任务
        self.msg_q = queue.Queue()
        self.worker = None
        self.running = False
        self.stop_requested = False
        self.tasks = []
        self.run_list = []
        self.run_t0 = None
        self.cur_task = None
        self.cur_t0 = None
        self.done_count = 0
        self._last_tick = 0
        self.lock_widgets = []
        self.collapsed, self._card_apply = {}, {}
        self.auto_run = False                       # 本次运行是定时触发的（结束时不弹窗）
        self.exit_when_done = "--run-schedule" in sys.argv[1:]
        self._last_sched_check = 0
        self.scale = max(1.0, root.winfo_fpixels("1i") / 96.0)

        root.report_callback_exception = self._on_tk_error   # 界面里的出错写进日志（以前会被悄悄吞掉）
        rotated = core.rotate_file(LOG_PATH)               # 日志超过 5 MB 自动换新文件，保留 3 份旧的
        self.log_file = open(LOG_PATH, "a", encoding="utf-8")
        self.settings = load_settings()
        clock.set_offset(self.settings.get("tz"))            # 时区：日期按钮、日志、文件名、定时下载都按它
        self.theme_choice = self.settings.get("theme", "light")
        if self.theme_choice not in yz_theme.CHOICES:
            self.theme_choice = "light"
        apply_theme(yz_theme.resolve(self.theme_choice))     # 先定配色再搭界面
        self.theme_fpf = THEME["FPF"]                       # 数据处理页（fpf.gui）用的配色
        self.sched = sp.normalize(self.settings.get("schedule"))
        self.fav_dirs = [d for d in (self.settings.get("fav_dirs") or []) if isinstance(d, str) and d.strip()]
        saved = self.settings.get("lists") or {}
        self.lists = {LIST_REPORT: list(saved.get(LIST_REPORT) or [rp.DEFAULT_ORG]),
                      LIST_TRANSFER: list(saved.get(LIST_TRANSFER) or DEFAULT_TRANSFER_FARMS),
                      LIST_GENETIC: list(saved.get(LIST_GENETIC) or []),
                      LIST_PEDIGREE: list(saved.get(LIST_PEDIGREE) or [])}
        for st in sw.STAGE_NAMES:
            self.lists[st] = list(saved.get(st) or sw.CONFIG["FARMS"])
        # 场 → 账号（场列表里「【账号】」分组）：{场列表名: {场名: 账号}}
        fa = self.settings.get("farm_accounts") or {}
        self.farm_acct = {k: {f: a for f, a in (fa.get(k) or {}).items() if isinstance(a, str) and a.strip()}
                          for k in self.lists}
        self.acct_rows = {}
        # 共用的场列表：每个场一行（场名、类型、账号）；猪只转移、母猪档案、遗传性状、系谱都从这里勾选
        self.farm_keys = [LIST_TRANSFER, *sw.STAGE_NAMES, LIST_GENETIC, LIST_PEDIGREE]
        saved_farms = self.settings.get("farms")
        if isinstance(saved_farms, list) and saved_farms:
            self.farms = normalize_farms(saved_farms)
        else:                                       # 旧版本：各功能各一份 → 合并成一份
            self.farms = farms_from_lists(self.lists, self.farm_acct, self.farm_keys)
            # 旧的「（场列表中全部场）」指的是那个功能自己的列表：合并后改成具体勾选那些场
            self._old_lists = {k: list(self.lists.get(k) or []) for k in self.farm_keys}
        self.farm_types = [t for t in (self.settings.get("farm_types") or DEFAULT_FARM_TYPES) if isinstance(t, str)]
        self._sync_farm_lists()

        root.title(APP_TITLE)
        set_icon(root)
        root.withdraw()                     # 先隐藏：界面搭好、尺寸算好再一次性显示，避免启动时闪烁 / 跳动
        self._init_style()
        self._build_ui()
        self._prefill_credentials()
        self._init_collapse()
        self._show_next_run()
        self._fit_window()
        self._bind_zoom()
        self._show_window()
        if rotated:
            self._append_log(f"日志文件超过 5 MB，旧日志已改名为「{os.path.basename(LOG_PATH)}.1」")
        if MIGRATED:
            self._append_log(f"设置、保存的账号、记住的登录等已搬到数据文件夹 {DATA_DIR}，"
                             f"以后卸载重装也不会丢（{'、'.join(MIGRATED)}）")
        if selftest:
            return
        self._handle_cli()
        threading.Thread(target=self._startup_chores, daemon=True).start()
        self.root.after(400, self._check_dir_on_start)
        if not self.exit_when_done:
            self.root.after(1500, self._refresh_windows_task)
        self._pump()
        root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _startup_chores(self):
        """窗口出来以后在后台做的事，不耽误打开界面：
        清理过期的出错截图；稍等一会再预先导入「数据处理」要用的 pandas 等库，第一次点开那一页就不用等。"""
        try:
            cleaned = core.clean_debug()                   # 出错截图只留 30 天内、最多 200 个
            if cleaned:
                self.msg_q.put(("log", f"已清理 debug 文件夹里 {cleaned} 个过期的出错截图 / 页面文件（保留 30 天内）"))
        except Exception:
            pass
        if self.exit_when_done:
            return
        time.sleep(2.0)                                    # 先让界面响应鼠标键盘，再在后台慢慢导入
        try:
            import fpf.gui  # noqa: F401
            import fpf.pipeline  # noqa: F401
        except Exception:
            pass                                           # 真点开时会再导入并显示错误

    def _refresh_windows_task(self):
        """换了程序位置（例如装到新文件夹、从单个 exe 换成安装版）后，让 Windows 计划任务指向现在这个程序。"""
        if not getattr(sys, "frozen", False) or self.sched.get("mode") != "windows":
            return

        def work():
            try:
                if sp.windows_task_exists():
                    ok, msg = sp.register_windows_task(self.sched)
                    if not ok:
                        self.msg_q.put(("log", f"提示：更新 Windows 计划任务的程序位置失败：{msg}"))
            except Exception:
                pass
        threading.Thread(target=work, daemon=True).start()

    # ---------------------------------------------------------------- 检查更新
    def _check_update(self):
        import webbrowser
        import yz_update as up
        btn = getattr(self, "update_btn", None)

        def busy(on, text=""):
            if btn is not None:
                btn.configure(state="disabled" if on else "normal")
            if text:
                self.status_var.set(text)

        def bg(fn, done):
            box = {}

            def work():
                try:
                    box["ok"] = fn()
                except Exception as e:
                    box["err"] = e
            t = threading.Thread(target=work, daemon=True)
            t.start()

            def poll():
                if t.is_alive():
                    self.root.after(200, poll)
                else:
                    done(box.get("ok"), box.get("err"))
            poll()

        def from_file():
            path = filedialog.askopenfilename(title="选择更新包", filetypes=[("更新包", "*.zip")], parent=self.root)
            if path:
                busy(True, "正在检查更新包，大约需要半分钟 ...")
                bg(lambda: up.install(up.Path(path), up.app_root(), up.runtime()), installed)

        def failed(err):
            busy(False, "没有更新")
            if isinstance(err, up.NeedsFullProgram):
                if messagebox.askyesno("需要完整的程序", f"{err}\n\n现在打开发布页下载吗？", parent=self.root):
                    webbrowser.open(up.LATEST)
                return
            ans = messagebox.askyesnocancel(
                "没有更新", f"{err}\n\n「是」= 从已下载的更新包文件更新\n「否」= 打开发布页", parent=self.root)
            if ans is True:
                from_file()
            elif ans is False:
                webbrowser.open(up.LATEST)

        def installed(version, err):
            if err is not None:
                return failed(err)
            busy(False, f"已更新到 {version}，重新打开程序后生效")
            up.note(f"已更新到 {version}。")
            messagebox.showinfo("更新完成", f"已更新到 {version}。\n关闭程序再打开就会使用新版本。", parent=self.root)

        def found(rel, err):
            if err is not None:
                return failed(err)
            if not up.is_newer(rel):
                busy(False, f"已是最新版本 {up.__version__}")
                messagebox.showinfo("检查更新", f"已是最新版本（{up.__version__}）。", parent=self.root)
                return
            if not rel.url:
                busy(False)
                if messagebox.askyesno("发现新版本", f"有新版本 {rel.version}，需要下载完整的安装程序。\n现在打开发布页吗？",
                                       parent=self.root):
                    webbrowser.open(up.LATEST)
                return
            size = f"（约 {rel.size / 1024:.0f} KB）" if rel.size else ""
            if not messagebox.askyesno("发现新版本", f"有新版本 {rel.version}，现在用的是 {up.__version__}。\n"
                                       f"下载小更新包{size}并更新吗？", parent=self.root):
                busy(False)
                return
            busy(True, f"正在下载并检查 {rel.version}，大约需要半分钟 ...")
            folder = tempfile.mkdtemp()
            bg(lambda: up.install(up.download(rel, up.Path(folder)), up.app_root(), up.runtime()), installed)

        busy(True, "正在检查有没有新版本 ...")
        bg(up.latest, found)

    def px(self, n):
        return int(n * self.scale)

    def _show_window(self):
        """显示窗口。分隔条位置要在窗口显示后才能算，所以先以全透明显示、摆好后再变为不透明，用户看不到中间过程。"""
        transparent = False
        try:
            self.root.attributes("-alpha", 0.0)
            transparent = True
        except tk.TclError:
            pass
        self.root.deiconify()
        if THEME["name"] == "dark":
            yz_theme.dark_title_bar(self.root)            # Windows 标题栏也变深色
        try:
            self.root.update_idletasks()
            self.root.update()
        except tk.TclError:
            pass
        self._restore_sash()
        if transparent:
            try:
                self.root.attributes("-alpha", 1.0)
            except tk.TclError:
                pass

    # ================================================================ 样式 / 布局
    def _init_style(self):
        """字体、缩放和配色。配色在 _apply_palette：浅灰窗口、白色内容区、绿色强调。"""
        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")             # 能改颜色的主题（界面配色见 _apply_palette）
        # Windows 上不列举全部字体（字体多的电脑要零点几秒）：雅黑和 Consolas 是 Windows 自带的
        fams = set() if sys.platform.startswith("win") else set(tkfont.families(self.root))
        if sys.platform.startswith("win"):
            family = "Microsoft YaHei UI"
        else:
            family = next((f for f in ("PingFang SC", "Noto Sans CJK SC", "WenQuanYi Zen Hei") if f in fams),
                          tkfont.nametofont("TkDefaultFont").actual("family"))
        for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            try:
                tkfont.nametofont(name).configure(family=family)
            except Exception:
                pass
        self.family = family
        self.mono = "Consolas" if sys.platform.startswith("win") else next(
            (f for f in ("Consolas", "Cascadia Mono", "WenQuanYi Zen Hei Mono", "Noto Sans Mono CJK SC") if f in fams),
            "TkFixedFont")
        self.zoom = min(max(float(self.settings.get("zoom", 1.0) or 1.0), 0.7), 1.6)
        self._fonts = {}

        def F(size=9, *w):
            """命名字体：缩放时只要改字号，所有用到它的控件一起变。"""
            key = (size,) + tuple(w)
            if key not in self._fonts:
                fam = self.mono if "mono" in w else family
                self._fonts[key] = tkfont.Font(family=fam, size=max(6, round(size * self.zoom)),
                                               weight="bold" if "bold" in w else "normal")
            return self._fonts[key]
        self.F = F
        self._scale_text_fonts()

        self._apply_palette(style)

    # 勾选框、圆角按钮的颜色跟着主题（yz_theme 里的 CHECK / ROUND）
    @property
    def CHECK_STYLES(self):
        return THEME["CHECK"]

    @property
    def ROUND_SETS(self):
        return THEME["ROUND"]

    def _make_round_elements(self, style):
        """圆角按钮 / 输入框 / 下划线页签：用代码画的图片做 ttk 元素（九宫格拉伸），替换 clam 的方角边框。"""
        if getattr(self, "_round_done", False):
            return
        self._round = {}
        r0 = max(5, round(self.px(8)))                                          # 按钮、输入框的圆角
        self._field_r1 = r0 + 1                                                 # 九宫格边框（控件内边距）
        # 底图不透明、四角涂成所在底色，所以放在灰底上的按钮要另做一套（名字带 _w）
        sets = [(n, st, C["seg"] if n in ("seg", "segon") else C["page"]) for n, st in self.ROUND_SETS.items()]
        sets += [(n + "_w", self.ROUND_SETS[n], C["window"]) for n in ("btn", "accent", "danger")]
        for name, states, edge in sets:
            r = max(4, round(self.px(6))) if name in ("seg", "segon") else r0
            size = 2 * r + 6
            big_w, big_h = 2 * (r + 1) + 160, 2 * (r + 1) + 40                 # 一般按钮、输入框一块就贴满
            imgs = []
            for fill, border in states:
                im = tk.PhotoImage(master=self.root)
                rounded_image(im, size, size, r, fill, border, bw=0 if fill == border else 1.0, edge=edge)
                imgs.append(nine_expand(self.root, im, r + 1, big_w, big_h))     # 放大，重绘时少贴几块
            self._round[name] = imgs
            normal, hover, pressed, disabled = imgs
            spec = [("disabled", disabled), ("pressed", pressed), ("active", hover)]
            if name == "field":
                spec = [("disabled", disabled), ("focus", hover)]
            try:
                style.element_create(f"Yz.{name}.bg", "image", normal, *spec, border=r + 1, sticky="nsew",
                                     width=size, height=size)        # 按小图算控件尺寸，不被放大的底图撑大
            except tk.TclError:
                pass
        # 卡片：大圆角 + 阴影（不透明）
        cr, sh = max(8, round(self.px(12))), max(3, round(self.px(5)))
        small = tk.PhotoImage(master=self.root)
        cs = card_image(small, cr, sh, C["page"], C["card_border"], C["window"])
        cb = cr + sh + 1
        self._round["card"] = [nine_expand(self.root, small, cb, 2 * cb + 400, 2 * cb + 200)]
        self.card_pad = (sh + max(3, round(cr * 0.35)), max(2, sh // 3) + max(3, round(cr * 0.35)) - 1,
                         sh + max(3, round(cr * 0.35)), sh + max(2, sh // 3) + max(3, round(cr * 0.35)))
        try:
            style.element_create("Yz.card.bg", "image", self._round["card"][0], border=cb, sticky="nsew",
                                 width=cs, height=cs)
        except tk.TclError:
            pass
        style.layout("Card.TFrame", [("Yz.card.bg", {"sticky": "nswe"})])
        # 胶囊：任务数小标签、页头状态、分段切换的底（圆角 = 高度一半）
        try:
            line = tkfont.Font(root=self.root, font=self.F(8)).metrics("linespace")
        except Exception:
            line = round(self.px(14))
        py = max(1, round(self.px(2)))
        pr = (line + 2 * py + 1) // 2                                   # 半径 = 胶囊高度的一半
        self._pill_pad = (2, py - pr)                                   # 九宫格边框已占 pr，文字往回收
        pills = {k: (fill, C["page"]) for k, (fill, _fg) in THEME["PILL"].items()}
        pills["HeadChip"] = (C["accent_soft"], C["page"])
        for name, (fill, edge) in pills.items():
            im = tk.PhotoImage(master=self.root)
            rounded_image(im, 2 * pr + 4, 2 * pr + 1, pr, fill, fill, bw=0, edge=edge)
            big = nine_expand(self.root, im, pr + 1, 2 * pr + 80, 2 * pr + 1)
            self._round["pill_" + name] = [big]
            try:
                style.element_create(f"Yz.pill{name}.bg", "image", big, border=(pr + 1, pr, pr + 1, pr),
                                     sticky="nsew", width=2 * pr + 4, height=2 * pr + 1)
            except tk.TclError:
                pass
            style.layout(f"{name}.TLabel", [(f"Yz.pill{name}.bg", {"sticky": "nswe", "children": [
                ("Label.padding", {"sticky": "nswe", "children": [("Label.label", {"sticky": "nswe"})]})]})])
        sr = max(6, round(self.px(9)))
        im = tk.PhotoImage(master=self.root)
        rounded_image(im, 2 * sr + 6, 2 * sr + 6, sr, C["seg"], C["seg"], bw=0, edge=C["page"])
        self._round["segbox"] = [nine_expand(self.root, im, sr + 1, 2 * sr + 300, 2 * sr + 40)]
        try:
            style.element_create("Yz.segbox.bg", "image", self._round["segbox"][0], border=sr + 1, sticky="nsew",
                                 width=2 * sr + 6, height=2 * sr + 6)
        except tk.TclError:
            pass
        style.layout("Seg.TFrame", [("Yz.segbox.bg", {"sticky": "nswe", "children": [
            ("Frame.padding", {"sticky": "nswe"})]})])
        # 下划线页签：普通是白底，选中时底部一条绿色粗线
        tab_n, tab_s, tab_h = (tk.PhotoImage(master=self.root) for _ in range(3))
        th = max(3, round(self.px(3)))
        for im, col, bot in ((tab_n, C["page"], None), (tab_h, C["tab_hover"], None),
                             (tab_s, C["page"], (C["accent"], th))):       # 页签底图没有透明像素，直接画大
            im.configure(width=140, height=th + 44)
            im.put(col, to=(0, 0, 140, th + 44))
            if bot:
                im.put(bot[0], to=(0, th + 44 - th, 140, th + 44))
        self._round["tab"] = [tab_n, tab_s, tab_h]
        try:
            style.element_create("Yz.tab.bg", "image", tab_n, ("selected", tab_s), ("active", tab_h),
                                 border=(2, 2, 2, th + 1), sticky="nsew",
                                 width=12, height=12)
        except tk.TclError:
            pass

        def btn(el):
            return [(f"Yz.{el}.bg", {"sticky": "nswe", "children": [
                ("Button.padding", {"sticky": "nswe", "children": [("Button.label", {"sticky": "nswe"})]})]})]
        for st, el in (("TButton", "btn"), ("Accent.TButton", "accent"), ("Big.Accent.TButton", "accent"),
                       ("Dark.TButton", "dark"), ("Danger.TButton", "danger"), ("Chip.TButton", "chip"),
                       ("ChipOn.TButton", "chipon"), ("Seg.TButton", "seg"), ("SegOn.TButton", "segon"),
                       ("Win.TButton", "btn_w"), ("Win.Danger.TButton", "danger_w"),
                       ("Win.Big.Accent.TButton", "accent_w")):
            style.layout(st, btn(el))
        style.layout("Link.TButton", [("Button.padding", {"sticky": "nswe", "children": [
            ("Button.label", {"sticky": "nswe"})]})])
        style.layout("TEntry", [("Yz.field.bg", {"sticky": "nswe", "children": [
            ("Entry.padding", {"sticky": "nswe", "children": [("Entry.textarea", {"sticky": "nswe"})]})]})])
        # 下拉框、年份框的细箭头（自己画；clam 的箭头要占很高，控件压不矮）。元素名以 downarrow / uparrow 结尾，
        # 点击箭头的默认行为（展开下拉、加减年份）照旧
        k = self.px(1)
        cw, chh, sw_, sh_ = round(18 * k), max(6, round(8 * k)), round(18 * k), max(6, round(7 * k))
        arrows = {
            "Yz.chev.downarrow": (chevron_image(self.root, cw, chh, [(5 * k, 2 * k), (9 * k, 6 * k), (13 * k, 2 * k)],
                                                C["muted"], 1.6 * k), cw),
            # 年份框上下箭头：和下拉箭头一样大（宽 8、高 4），上下各占一半高度
            "Yz.spin.uparrow": (chevron_image(self.root, sw_, sh_, [(5 * k, 5.5 * k), (9 * k, 1.5 * k),
                                                                     (13 * k, 5.5 * k)], C["muted"], 1.6 * k), sw_),
            "Yz.spin.downarrow": (chevron_image(self.root, sw_, sh_, [(5 * k, 1.5 * k), (9 * k, 5.5 * k),
                                                                       (13 * k, 1.5 * k)], C["muted"], 1.6 * k), sw_),
        }
        self._round["arrows"] = [im for im, _ in arrows.values()]
        try:
            line = tkfont.Font(root=self.root, font=self.F(9)).metrics("linespace")
        except Exception:
            line = round(self.px(16))
        r1_ = self._field_r1
        full = 2 * r1_ + line + 2 * ((round(self.px(27)) - 2 * r1_ - line) // 2)   # 和输入框同样的实际高度
        half = (full - 4) // 2                                                  # 年份框上下箭头各占一半
        for name, (im, w_) in arrows.items():
            try:
                style.element_create(name, "image", im, sticky="", width=w_,
                                     height={"Yz.spin.uparrow": half, "Yz.spin.downarrow": full - 4 - half}.get(name, 1))   # 下拉箭头高度不撑大控件
            except tk.TclError:
                pass
        style.layout("TCombobox", [("Yz.field.bg", {"sticky": "nswe", "children": [
            ("Yz.chev.downarrow", {"side": "right", "sticky": "ns"}),
            ("Combobox.padding", {"expand": "1", "sticky": "nswe", "children": [
                ("Combobox.textarea", {"sticky": "nswe"})]})]})])
        # 年份框的底图：圆角一样，但上下只留 2 像素内边距，箭头才放得下标准大小
        r1 = self._field_r1
        fi = self._round["field"]
        try:
            style.element_create("Yz.spinfield.bg", "image", fi[0], ("disabled", fi[3]), ("focus", fi[1]),
                                 border=r1, padding=(r1, 2, 2, 2), sticky="nsew",
                                 width=2 * r1 + 4, height=2 * r1 + 4)
        except tk.TclError:
            pass
        style.layout("TSpinbox", [("Yz.spinfield.bg", {"sticky": "nswe", "children": [
            ("null", {"side": "right", "sticky": "ns", "children": [
                ("Yz.spin.uparrow", {"side": "top", "sticky": "nswe"}),
                ("Yz.spin.downarrow", {"side": "bottom", "sticky": "nswe"})]}),
            ("Spinbox.padding", {"sticky": "nswe", "children": [("Spinbox.textarea", {"sticky": "nswe"})]})]})])
        style.layout("Under.TNotebook.Tab", [("Yz.tab.bg", {"sticky": "nswe", "children": [
            ("Notebook.padding", {"side": "top", "sticky": "nswe", "children": [
                ("Notebook.label", {"side": "top", "sticky": ""})]})]})])
        style.layout("Main.TNotebook.Tab", [])                       # 最上面三页改由页头的分段按钮切换
        # 分隔线：clam 的分隔线按底色画立体边，深色时是一条亮线，改成一像素的纯色线
        sep = tk.PhotoImage(master=self.root, width=4, height=4)
        sep.put(C["border"], to=(0, 0, 4, 4))
        self._round["sep"] = [sep]
        try:
            style.element_create("Yz.sep", "image", sep, sticky="nsew", width=1, height=1)
        except tk.TclError:
            pass
        for orient in ("Horizontal", "Vertical"):
            style.layout(f"{orient}.TSeparator", [("Yz.sep", {"sticky": "nswe"})])
        self._round_done = True

    def _make_check_images(self):
        """勾选框图片：第一次创建，之后（缩放时）按新尺寸重画同一批图片，控件自动更新。"""
        n = max(11, round(self.px(15) * self.zoom))
        if getattr(self, "_chk_size", None) == n:
            return
        if not hasattr(self, "_chk"):
            self._chk = {k: tk.PhotoImage(master=self.root) for k in self.CHECK_STYLES}
        for k, (checked, fill, border) in self.CHECK_STYLES.items():
            draw_checkbox(self._chk[k], n, checked, fill, border, bg=C["page"], gap=max(3, round(n * 0.35)))
        self._chk_size = n

    def _apply_palette(self, style):
        """配色：浅灰窗口、白色内容区、绿色强调（clam 主题才能改颜色，Windows 的 vista 主题改不了）。"""
        F = self.F
        W, P, B, L, T, M, A = C["window"], C["page"], C["border"], C["line"], C["text"], C["muted"], C["accent"]
        self.root.configure(bg=W)
        self.root.option_add("*TCombobox*Listbox.font", F(9))
        self.root.option_add("*TCombobox*Listbox.selectBackground", C["select"])
        self.root.option_add("*TCombobox*Listbox.selectForeground", T)
        self.root.option_add("*TCombobox*Listbox.background", C["field"])
        self.root.option_add("*TCombobox*Listbox.foreground", T)
        for cls in ("Text", "Listbox"):                 # 普通 Tk 文本框 / 列表（含数据处理页里的）跟着主题
            self.root.option_add(f"*{cls}.background", C["field"])
            self.root.option_add(f"*{cls}.foreground", T)
            self.root.option_add(f"*{cls}.selectBackground", C["select"])
            self.root.option_add(f"*{cls}.selectForeground", T)
        self.root.option_add("*Text.insertBackground", T)
        for cls in ("Text", "Listbox"):                 # 平的细边框（默认的立体凹边在深色下是一圈亮边）
            self.root.option_add(f"*{cls}.highlightBackground", B)
            self.root.option_add(f"*{cls}.highlightColor", A)
            self.root.option_add(f"*{cls}.relief", "flat")
            self.root.option_add(f"*{cls}.borderWidth", 0)
            self.root.option_add(f"*{cls}.highlightThickness", 1)
        self.root.option_add("*Toplevel.background", C["page"])
        self.root.option_add("*Menu.background", C["page"])
        self.root.option_add("*Menu.foreground", T)
        style.configure(".", font=F(9), background=P, foreground=T, bordercolor=L, lightcolor=P, darkcolor=P,
                        troughcolor=C["trough"], focuscolor=A, selectbackground=C["select"], selectforeground=T,
                        fieldbackground=P, insertcolor=T, arrowcolor=M)
        for w in ("TLabel", "TButton", "TCheckbutton", "TRadiobutton", "TEntry", "TCombobox", "TSpinbox",
                  "TLabelframe.Label", "TNotebook.Tab"):
            style.configure(w, font=F(9))
        style.configure("TFrame", background=P)
        style.configure("Window.TFrame", background=W)
        style.configure("TLabel", background=P, foreground=T)
        # 按钮、输入框、下划线页签：圆角图片元素（方案 A：精致卡片）
        self._make_round_elements(style)
        # 输入框、下拉框、年份框、按钮统一高度（100% 时 27 像素）：圆角底图的九宫格边框本身占 r+1 像素，
        # 再按字高算上下 padding（可以是负数）
        H = round(self.px(27))
        try:
            line = tkfont.Font(root=self.root, font=F(9)).metrics("linespace")
        except Exception:
            line = round(self.px(16))
        py = (H - 2 * getattr(self, "_field_r1", 9) - line) // 2
        self._pad_y = py
        style.configure("TButton", padding=(6, py), foreground=T, background=P, width=0)
        # 背景色只用于圆角外面，不随状态变（clam 默认禁用 / 按下时会换成灰色，四角就露出方块）
        style.map("TButton", foreground=[("disabled", C["faint"])], background=[], lightcolor=[], darkcolor=[])
        style.configure("Accent.TButton", foreground=C["on_accent"], font=F(9, "bold"), padding=(8, py))
        style.map("Accent.TButton", foreground=[("disabled", C["on_accent"] if THEME["name"] == "light" else C["faint"])])
        style.configure("Big.Accent.TButton", foreground=C["on_accent"], font=F(10, "bold"), padding=(14, 2))
        style.configure("Danger.TButton", foreground=C["danger"], padding=(6, py))
        style.map("Danger.TButton", foreground=[("disabled", C["faint"])])
        style.configure("Zoom.TButton", padding=(0, 0), width=-2)
        style.configure("Chip.TButton", padding=(3, py), width=-4, foreground=T)
        style.configure("ChipOn.TButton", padding=(3, py), width=-4, foreground=A, font=F(9, "bold"))
        # 圆角外面露出来的是样式的 background：放在灰底上的按钮要用灰色，否则四角是白的
        for st in ("Win.TButton", "Win.Danger.TButton", "Win.Big.Accent.TButton"):
            style.configure(st, background=W)
        style.configure("Seg.TButton", background=C["seg"], padding=(10, -1), foreground=C["label"], font=F(9, "bold"))
        style.configure("SegOn.TButton", background=C["seg"], padding=(10, -1), foreground=T, font=F(9, "bold"))
        style.configure("Link.TButton", padding=(6, 2), foreground=A, background=P, font=F(9))
        style.map("Link.TButton", foreground=[("disabled", C["faint"]), ("active", C["accent_hover"])],
                  background=[("active", P)])
        style.configure("Page.TButton")
        # 勾选框：clam 主题自带的是叉号，换成自己画的对号（绿底白勾）
        self._make_check_images()
        try:
            style.element_create("Yz.Checkbutton.indicator", "image", self._chk["off"],
                                 ("disabled", "selected", self._chk["dis_on"]), ("disabled", self._chk["dis_off"]),
                                 ("selected", self._chk["on"]), ("active", self._chk["hover"]),
                                 border=0, sticky="")
        except tk.TclError:
            pass                                       # 已经建过（重复调用时）
        style.layout("TCheckbutton", [("Checkbutton.padding", {"sticky": "nswe", "children": [
            ("Yz.Checkbutton.indicator", {"side": "left", "sticky": ""}),
            ("Checkbutton.focus", {"side": "left", "sticky": "w", "children": [
                ("Checkbutton.label", {"sticky": "nswe"})]})]})])
        style.configure("TCheckbutton", padding=(0, 2, 4, 2))
        # 勾选框、输入框
        for w in ("TCheckbutton", "TRadiobutton"):
            style.configure(w, background=P, indicatorbackground=P, indicatorforeground=A,
                            upperbordercolor=L, lowerbordercolor=L)
            style.map(w, background=[("active", P)], indicatorbackground=[("disabled", C["disabled_bg"])],
                      foreground=[("disabled", C["faint"])])
        for w in ("TEntry", "TCombobox", "TSpinbox"):
            style.configure(w, fieldbackground=P, background=P, bordercolor=L, lightcolor=P, darkcolor=P,
                            arrowcolor=M, padding=(4, py))   # 圆角边框已占 r+1 像素
            style.map(w, bordercolor=[("focus", A)], lightcolor=[("focus", P)],
                      fieldbackground=[("readonly", P), ("disabled", C["disabled_bg"])],
                      foreground=[("disabled", C["faint"])])
        sy = py + getattr(self, "_field_r1", 9) - 2                           # 年份框底图上下只留 2
        style.configure("TSpinbox", padding=(4, sy, 4, sy - 1))
        style.configure("TCombobox", bordercolor=P, arrowsize=self.px(12))   # 下拉箭头融进圆角框里
        # 选中文字的底色：clam 默认失去焦点时是深灰色块（下拉选完后整段文字被灰底盖住）。
        # 只读下拉框不显示选中底色；可输入的下拉框在输入时用浅绿色，离开后不显示
        style.map("TCombobox", bordercolor=[("focus", P)],
                  selectbackground=[("readonly", P), ("focus", C["select"]), ("!focus", P)],
                  selectforeground=[("readonly", T), ("focus", T), ("!focus", T)])
        style.map("TEntry", selectbackground=[("focus", C["select"]), ("!focus", P)],
                  selectforeground=[("focus", T), ("!focus", T)])
        style.map("TSpinbox", selectbackground=[("focus", C["select"]), ("!focus", P)],
                  selectforeground=[("focus", T), ("!focus", T)])
        if not getattr(self, "_edit_menu_bound", False):       # 所有输入框右键菜单：剪切 / 复制 / 粘贴 / 全选
            for cls in ("Text", "Entry", "TEntry", "TCombobox", "TSpinbox", "Spinbox"):
                self.root.bind_class(cls, "<Button-3>", self._edit_menu, add="+")
                if sys.platform == "darwin":
                    self.root.bind_class(cls, "<Button-2>", self._edit_menu, add="+")
            self._edit_menu_bound = True
        if not getattr(self, "_cb_clear_bound", False):        # 选完后顺手清掉选中状态
            self.root.bind_class("TCombobox", "<<ComboboxSelected>>",
                                 lambda e: e.widget.after_idle(e.widget.selection_clear), add="+")
            self._cb_clear_bound = True
        # 页签：最上面一层灰底，选中的白色；下载功能页签选中时绿色字
        style.configure("Main.TNotebook", background=W, bordercolor=W, lightcolor=W, darkcolor=W, tabmargins=0,
                        borderwidth=0)
        style.layout("Main.TNotebook", [("Notebook.client", {"sticky": "nswe"})])
        # 下载功能页签：白底，选中的字变绿、下面一条绿线
        style.configure("Under.TNotebook", background=P, bordercolor=P, lightcolor=P, darkcolor=P,
                        tabmargins=(12, 2, 12, 0), borderwidth=0)
        style.configure("Under.TNotebook.Tab", padding=(10, 9, 10, 9), foreground=M, background=P, font=F(9))
        style.map("Under.TNotebook.Tab", foreground=[("selected", A)], font=[("selected", F(9, "bold"))])
        style.configure("Main.TNotebook.Tab", padding=(22, 7), font=F(10, "bold"), background=W, foreground=C["label"],
                        bordercolor=W, lightcolor=W)
        style.map("Main.TNotebook.Tab", background=[("selected", P)], foreground=[("selected", T)],
                  font=[("selected", F(10, "bold"))],
                  bordercolor=[("selected", P)], lightcolor=[("selected", P)], expand=[("selected", (0, 0, 0, 0))])
        # 其他页签（数据处理页等）也用同样的下划线样式
        style.configure("TNotebook", background=P, bordercolor=C["card_border"], lightcolor=P, darkcolor=P,
                        tabmargins=(6, 2, 6, 0))
        style.layout("TNotebook.Tab", style.layout("Under.TNotebook.Tab"))
        style.configure("TNotebook.Tab", padding=(10, 8, 10, 8), background=P, foreground=M)
        style.map("TNotebook.Tab", foreground=[("selected", A)], font=[("selected", F(9, "bold"))])
        style.configure("TLabelframe", background=P, bordercolor=B, lightcolor=P, darkcolor=P, relief="solid")
        style.configure("TLabelframe.Label", background=P, foreground=T)
        style.configure("TPanedwindow", background=P)
        style.configure("Sash", sashthickness=self.px(8), gripcount=0, background=P, lightcolor=P, bordercolor=P)
        style.configure("TSeparator", background=B, lightcolor=B, darkcolor=B, bordercolor=B)
        # 表格
        style.configure("Treeview", rowheight=self._row_h(), font=F(9), background=P, fieldbackground=P,
                        foreground=T, bordercolor=B, lightcolor=P, darkcolor=P)
        style.map("Treeview", background=[("selected", C["select"])], foreground=[("selected", T)])
        style.configure("Treeview.Heading", font=F(9, "bold"), background=C["head"], foreground=C["label"],
                        bordercolor=B, lightcolor=C["head"], darkcolor=B, relief="flat", padding=(6, 5))
        style.map("Treeview.Heading", background=[("active", C["heading_active"])])
        style.configure("TScrollbar", background=C["scroll"], troughcolor=C["head"], bordercolor=C["head"],
                        lightcolor=C["scroll"], darkcolor=C["scroll"], arrowcolor=M, gripcount=0)
        style.map("TScrollbar", background=[("active", C["scroll_active"])])
        style.configure("Horizontal.TProgressbar", background=A, troughcolor=C["trough"], bordercolor=C["trough"],
                        lightcolor=A, darkcolor=A)
        style.configure("Accent.Horizontal.TProgressbar", background=A, troughcolor=C["trough"], bordercolor=C["trough"],
                        lightcolor=A, darkcolor=A, thickness=self.px(8))
        style.configure("Log.Vertical.TScrollbar")
        # 文字样式
        style.configure("Hint.TLabel", foreground=M)
        style.configure("Page.TLabel", background=W)
        style.configure("Page.TFrame", background=W)
        style.configure("Win.TLabel", background=W, foreground=C["label"])
        # 页头
        style.configure("Head.TFrame", background=P)
        style.configure("HeadTitle.TLabel", background=P, font=F(11, "bold"))
        style.configure("HeadSub.TLabel", background=P, foreground=C["sub"], font=F(8))
        style.configure("HeadChip.TLabel", background=P, foreground=A, padding=self._pill_pad, font=F(8))
        style.configure("Seg.TFrame", background=P)            # 圆角外面是页头的白色
        # 任务数小标签
        for name, (bg, fg) in THEME["PILL"].items():
            # background 是圆角外面露出来的颜色（= 所在卡片的白色），胶囊本身的颜色在底图里
            style.configure(f"{name}.TLabel", background=P, foreground=fg, padding=self._pill_pad, font=F(8))
        style.configure("CardFoot.TFrame", background=C["foot"])
        style.configure("CardFoot.TLabel", background=C["foot"], foreground=C["sub"])
        style.configure("CardTitle.TLabel", font=F(10, "bold"))
        style.configure("Section.TLabel", font=F(10, "bold"))
        style.configure("Stat.TLabel", foreground=M)
        style.configure("StatStrong.TLabel", foreground=C["accent_text"], font=F(9, "bold"))
        style.configure("Title.TLabel", font=F(10, "bold"))
        style.configure("PageTitle.TLabel", font=F(10, "bold"))
        style.configure("PageHint.TLabel", foreground=C["accent_text"], background=W)
        style.configure("Link.TLabel", foreground=A, font=F(9, "bold"))
        style.configure("LogLine.TLabel", foreground=C["label"], font=F(9, "mono"), background=C["log_bg"])
        for k, col in LOG_COLOR.items():                 # 收起时那一行也按内容上色
            style.configure(f"LogLine{k}.TLabel", foreground=col, font=F(9, "mono"), background=C["log_bg"])
        style.configure("LogBar.TFrame", background=C["log_bg"])
        style.configure("LogBar.TLabel", background=C["log_bg"], font=F(9, "bold"))
        style.configure("LogBarHint.TLabel", background=C["log_bg"], foreground=M)
        # 顶部摘要条（浅绿）
        style.configure("Strip.TFrame", background=C["strip"])
        style.configure("Strip.TLabel", background=C["strip"], foreground=T)
        style.configure("StripMuted.TLabel", background=C["strip"], foreground=M)
        style.configure("StripOk.TLabel", background=C["strip"], foreground=A)
        style.configure("StripSep.TLabel", background=C["strip"], foreground=C["strip_sep"])
        style.configure("StripLink.TLabel", background=C["strip"], foreground=A, font=F(9, "bold"))

    def _init_collapse(self):
        """下载页摘要条跟着设置变化。（以前的「账号与设置」「添加下载任务」折叠框已去掉。）"""
        for v in (self.user_var, self.dir_var, self.headless_var, self.keep_login_var, self.folder_mode_var,
                  self.api_var, self.r_recent):
            v.trace_add("write", lambda *a: self._update_settings_summary())
        self._update_settings_summary()

    def _update_settings_summary(self):
        """页头：版本 · 账号 · 保存位置；右边的绿色小标签显示运行方式（点它到设置页）。"""
        from yz_version import __version__ as ver
        user = self.user_var.get().strip() or "未填账号"
        self.head_sub.set(f"v{ver}  ·  {user}  ·  {self.dir_var.get().strip() or default_root()}")
        flags = [n for n, v in (("记住登录", self.keep_login_var), ("接口加速", self.api_var),
                                ("后台运行", self.headless_var)) if v.get()]
        self.head_chip.set("● " + " · ".join(flags) if flags else "设置运行方式 ›")

    # ---------------------------------------------------------------- 缩放
    def _row_h(self):
        return max(18, int(self.px(28) * self.zoom))

    def _bind_zoom(self):
        for seq, d in (("<Control-plus>", 1), ("<Control-equal>", 1), ("<Control-KP_Add>", 1),
                       ("<Control-minus>", -1), ("<Control-KP_Subtract>", -1)):
            self.root.bind_all(seq, lambda e, d=d: self._zoom_step(d))
        self.root.bind_all("<Control-Key-0>", lambda e: self._set_zoom(1.0))
        self.root.bind_all("<Control-MouseWheel>", lambda e: self._zoom_step(1 if e.delta > 0 else -1))
        self.root.bind_all("<Control-Button-4>", lambda e: self._zoom_step(1))
        self.root.bind_all("<Control-Button-5>", lambda e: self._zoom_step(-1))
        self._update_zoom_label()

    ZOOMS = (0.7, 0.8, 0.9, 1.0, 1.1, 1.2, 1.3, 1.4, 1.5, 1.6)

    def _zoom_step(self, d):
        z = self.ZOOMS
        i = min(range(len(z)), key=lambda k: abs(z[k] - self.zoom))
        self._set_zoom(z[min(max(i + d, 0), len(z) - 1)])
        return "break"

    def _set_zoom(self, z):
        """界面缩放：字体、表格行高、列宽一起按比例变（Ctrl + 滚轮 / Ctrl + 加减号 / Ctrl + 0 还原）。"""
        if abs(z - self.zoom) < 1e-6:
            return
        self.zoom = z
        for key, f in self._fonts.items():
            f.configure(size=max(6, round(key[0] * z)))
        self._scale_text_fonts()
        self._make_check_images()
        ttk.Style().configure("Treeview", rowheight=self._row_h())
        for c, w in self.col_widths.items():
            self.tree.column(c, width=int(self.px(w) * z))
        self._fill_tree_width()
        if self.proc:
            self.proc.set_zoom(z)
        self._update_zoom_label()
        self.root.after(60, self.nb.fit_height)
        self.root.after(80, self._restore_sash)

    TEXT_FONT_PT = 9     # 输入框 / 下拉框 / 数字框（TkTextFont）在 100% 时的字号

    def _scale_text_fonts(self):
        """ttk 的输入框、下拉框、数字框用的是系统命名字体 TkTextFont，不走自定义字体，要单独跟着缩放。"""
        for name in ("TkTextFont", "TkDefaultFont"):
            try:
                tkfont.nametofont(name).configure(size=max(6, round(self.TEXT_FONT_PT * self.zoom)))
            except tk.TclError:
                pass

    def _update_zoom_label(self):
        if hasattr(self, "zoom_var"):
            self.zoom_var.set(f"{round(self.zoom * 100)}%")

    def _card(self, parent):
        """白色卡片（浅灰细边框），放在灰色窗口底上。"""
        return ttk.Frame(parent, style="Card.TFrame", padding=self.card_pad)

    def _build_header(self, parent):
        """页头：图标、软件名和当前账号 / 保存位置、三页切换、运行方式、缩放、使用说明。"""
        head = ttk.Frame(parent, style="Head.TFrame", padding=(16, 9, 16, 9))
        head.grid(row=0, column=0, sticky="ew")
        tk.Frame(parent, bg=C["card_border"], height=1).grid(row=1, column=0, sticky="ew")
        try:
            icon = tk.PhotoImage(master=self.root, file=os.path.join(os.path.dirname(os.path.abspath(__file__)), "icon.png"))
            k = max(1, round(icon.width() / self.px(34)))
            self._head_icon = icon.subsample(k, k)
            ttk.Label(head, image=self._head_icon, background=C["page"]).pack(side="left", padx=(0, 10))
        except Exception:
            pass
        box = ttk.Frame(head, style="Head.TFrame")
        box.pack(side="left")
        ttk.Label(box, text=APP_TITLE, style="HeadTitle.TLabel").pack(anchor="w")
        self.head_sub = tk.StringVar()
        ttk.Label(box, textvariable=self.head_sub, style="HeadSub.TLabel").pack(anchor="w")

        seg = ttk.Frame(head, style="Seg.TFrame", padding=4)
        seg.pack(side="left", padx=(28, 0))
        self.seg_btns = []
        for i, name in enumerate(("数据下载", "组合任务", "数据处理", "设置")):
            b = ttk.Button(seg, text=name, style="SegOn.TButton" if i == 0 else "Seg.TButton",
                           command=lambda i=i: self.main_nb.select(i), takefocus=False)
            b.pack(side="left", padx=1)
            self.seg_btns.append(b)

        ttk.Button(head, text="使用说明", command=self._open_docs).pack(side="right")
        ttk.Button(head, text="最适窗口", command=self._best_fit).pack(side="right", padx=(0, 8))
        zm = ttk.Frame(head, style="Head.TFrame")
        zm.pack(side="right", padx=(0, 12))
        ttk.Button(zm, text="－", style="Zoom.TButton", command=lambda: self._zoom_step(-1)).pack(side="left")
        self.zoom_var = tk.StringVar()
        zl = ttk.Label(zm, textvariable=self.zoom_var, width=5, anchor="center", cursor="hand2", background=C["page"])
        zl.pack(side="left")
        zl.bind("<Button-1>", lambda e: self._set_zoom(1.0))
        ttk.Button(zm, text="＋", style="Zoom.TButton", command=lambda: self._zoom_step(1)).pack(side="left")
        self.head_chip = tk.StringVar()
        chip = ttk.Label(head, textvariable=self.head_chip, style="HeadChip.TLabel", cursor="hand2")
        chip.pack(side="right", padx=(0, 14))
        chip.bind("<Button-1>", self._show_settings)

    def _sync_segments(self):
        try:
            idx = self.main_nb.index("current")
        except tk.TclError:
            return
        for i, b in enumerate(getattr(self, "seg_btns", [])):
            b.configure(style="SegOn.TButton" if i == idx else "Seg.TButton")

    def _build_ui(self):
        self.root.rowconfigure(2, weight=1)
        self.root.columnconfigure(0, weight=1)
        self._build_header(self.root)
        # 三页：数据下载 / 数据处理 / 设置（页签本身隐藏，由页头的分段按钮切换）
        self.main_nb = ttk.Notebook(self.root, style="Main.TNotebook", takefocus=False)
        self.main_nb.grid(row=2, column=0, sticky="nsew")
        outer = ttk.Frame(self.main_nb, style="Window.TFrame", padding=(10, 10, 10, 10))
        self.main_nb.add(outer, text="数据下载")
        self.combo_frame = ttk.Frame(self.main_nb, style="Window.TFrame", padding=(10, 10, 10, 10))
        self.combo_frame.grid_propagate(False)     # 组合任务页内容多：不让它撑大窗口（窗口默认大小由数据下载页决定）
        self.main_nb.add(self.combo_frame, text="组合任务")
        self.proc_frame = ttk.Frame(self.main_nb, padding=(10, 10, 10, 6))
        self.main_nb.add(self.proc_frame, text="数据处理")
        self.settings_frame = ttk.Frame(self.main_nb, style="Window.TFrame")
        self.main_nb.add(self.settings_frame, text="设置")
        self.proc = None
        self.main_nb.bind("<<NotebookTabChanged>>", self._on_main_tab)

        # 设置页内容多：窗口矮时可以上下滚动（内容放得下时不显示滚动条）
        settings_inner = self._scroll_page(self.settings_frame)
        self._build_settings_page(settings_inner)          # 先建设置页：页头要显示里面的账号、目录

        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)
        # 卡片 1：下载功能页签，只放这类任务自己的条件
        c1 = self._card(outer)
        c1.grid(row=0, column=0, sticky="ew")
        c1.columnconfigure(0, weight=1)
        self.nb = TabBar(c1, style="Under.TNotebook", on_change=lambda i: self._auto_clear_done())
        self.nb.grid(row=0, column=0, sticky="ew")
        self._tab_report(self.nb)
        self._tab_transfer(self.nb)
        self._tab_sow(self.nb)
        self._tab_genetic(self.nb)
        self._tab_ebv(self.nb)
        self._tab_pedigree(self.nb)
        self._add_acct_rows()
        try:
            self.nb.select(int(self.settings.get("tab", 0)))
        except Exception:
            pass
        self.root.after_idle(self.nb.fit_height)

        # 卡片 2：任务列表 + 日志
        c2 = self._card(outer)
        c2.grid(row=1, column=0, sticky="nsew", pady=(6, 0))   # 卡片四周自带阴影留白
        c2.columnconfigure(0, weight=1)
        c2.rowconfigure(1, weight=1)
        self._build_task_head(c2)
        self.paned = ttk.PanedWindow(c2, orient="vertical")
        self.paned.grid(row=1, column=0, sticky="nsew")
        self._build_task_list(self.paned)
        self._build_log(c2)
        self._build_bottom_bar(outer)
        self._build_combo_page(self.combo_frame)          # 用到运行日志的样式、开始 / 停止按钮，放在最后建

    def _open_docs(self, anchor=""):
        """用默认浏览器打开使用说明网站（只有点了才联网）。"""
        import webbrowser
        try:
            webbrowser.open(DOCS_URL + anchor)
        except Exception as e:
            messagebox.showinfo("使用说明", f"没能打开浏览器，请手动打开：\n{DOCS_URL}\n\n（{e}）")

    def _show_settings(self, _e=None):
        self.main_nb.select(self.settings_frame)

    def _on_tk_error(self, exc, val, tb):
        import traceback
        text = "".join(traceback.format_exception(exc, val, tb))
        try:
            self._append_log(f"程序出错：{exc.__name__}: {val}（详细见日志文件）")
            self.log_file.write(text + "\n")
            self.log_file.flush()
        except Exception:
            sys.stderr.write(text)
        if getattr(self, "running", False) and not (getattr(self, "worker", None) and self.worker.is_alive()):
            self._set_running(False)                   # 下载线程没在跑：别一直显示「正在运行」

    def _schema_alert(self, alerts):
        """下载后整理时发现表头有变化：日志里标红，界面弹窗提醒（定时下载不弹窗，只写日志）。"""
        for a in alerts:
            self._append_log("警告：表头有变化 — " + a)
        if self.exit_when_done:
            return
        text = "\n".join("· " + a for a in alerts[:5]) + (f"\n… 还有 {len(alerts) - 5} 处" if len(alerts) > 5 else "")
        self.root.after(200, lambda: messagebox.showwarning(
            "表头有变化",
            "平台导出的表头和以前不同。已按同一列对齐整理，请核对：\n\n" + text
            + "\n\n哪些文件不同见整理结果旁边的「文件核对.csv」（有问题的排在最前面），"
            "具体改了哪些列见「列变化记录.csv」；确认是改名的列可在「数据处理 → 列名对照」里加一条。",
            parent=self.root))

    def _after_check(self, row, kind, text=None):
        """「下载后整理成 R / CSV 文件」：这个功能的任务下载完，把下载文件夹里所有同类数据（不只是这次下载的）
        按「数据处理」页里的设置合并整理。文字里的格式跟着「数据处理」页这个功能选的导出格式。"""
        import app_fpf
        if not hasattr(self, "after_vars"):
            self.after_vars, self.after_checks = {}, {}
        saved = dict(self.settings.get("fpf_after") or {})
        if "sowfile" in saved and "sow" not in saved:                 # v1.3–1.5 把母猪档案记成了 "sowfile"
            saved["sow"] = saved["sowfile"]
        v = tk.BooleanVar(value=bool(saved.get(kind, True)))         # 默认打开
        self.after_vars[kind] = v
        c = ttk.Checkbutton(row, text=text or app_fpf.after_label(kind), variable=v)
        c.pack(side="right", padx=(0, 16))
        self.after_checks[kind] = c
        self.lock_widgets.append(c)

    def refresh_after_labels(self, cfg=None):
        """「数据处理」页改了导出格式时调用：勾选框文字跟着变成 .rds / .csv。"""
        import app_fpf
        for kind, c in getattr(self, "after_checks", {}).items():
            c.configure(text=app_fpf.after_label(kind, cfg))

    # ---------------------------------------------------------------- 数据处理页（用到时才加载 pandas）
    def _on_main_tab(self, _e=None):
        self._sync_segments()
        try:
            cur = self.main_nb.select()
        except tk.TclError:
            return
        if cur == str(self.proc_frame) and self.proc is None \
                and not getattr(self, "_proc_loading", False):
            self._proc_loading = True
            self._build_process_page()

    def _build_process_page(self):
        wait = ttk.Label(self.proc_frame, text="正在加载数据处理功能（第一次需要几秒）…", style="Hint.TLabel")
        wait.pack(pady=40)
        self.root.update_idletasks()

        def build():
            try:
                import app_fpf
                self.proc = app_fpf.ProcessPage(self, self.proc_frame)
            except Exception as e:
                self.proc = False
                self._append_log(f"数据处理功能加载失败：{type(e).__name__}: {e}")
                ttk.Label(self.proc_frame, text=f"数据处理功能加载失败：{e}", foreground=C["danger"]).pack()
                return
            finally:
                wait.destroy()
        self.root.after(30, build)

    def _scroll_page(self, holder):
        """在 holder 里放一个可上下滚动的区域，返回放内容的框（宽度跟着窗口）。"""
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)
        cv = tk.Canvas(holder, highlightthickness=0, borderwidth=0, background=C["window"])
        cv.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(holder, orient="vertical", command=cv.yview)
        inner = ttk.Frame(cv, style="Window.TFrame", padding=(10, 10, 10, 10))
        win = cv.create_window(0, 0, window=inner, anchor="nw")

        def layout(_e=None):
            need = inner.winfo_reqheight()
            have = cv.winfo_height()
            cv.itemconfigure(win, width=cv.winfo_width(), height=max(need, have))
            cv.configure(scrollregion=(0, 0, cv.winfo_width(), max(need, have)))
            if need > have + 1:
                sb.grid(row=0, column=1, sticky="ns")
                cv.configure(yscrollcommand=sb.set)
            else:
                sb.grid_remove()
                cv.configure(yscrollcommand="")
                cv.yview_moveto(0)
        cv.bind("<Configure>", layout)
        inner.bind("<Configure>", layout)

        def wheel(e):                                  # 只在鼠标停在这一页上时滚动
            if not sb.winfo_ismapped():
                return
            try:
                w = cv.winfo_containing(e.x_root, e.y_root)
            except (tk.TclError, KeyError):
                return
            if w is None or not str(w).startswith(str(cv)) or isinstance(w, (ttk.Combobox, ttk.Spinbox)):
                return
            cv.yview_scroll(-1 if (getattr(e, "delta", 0) > 0 or getattr(e, "num", 0) == 4) else 1, "units")
        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            cv.bind_all(seq, wheel, add="+")
        return inner

    def _settings_card(self, parent, title, row, column, columnspan=1):
        """设置页的一张卡片：白底细边框，标题在卡片里面；返回放内容的框。"""
        card = self._card(parent)
        card.grid(row=row, column=column, columnspan=columnspan, sticky="nsew",
                  padx=(0 if column == 0 else 3, 0 if column + columnspan >= 2 else 3), pady=(0, 6))
        ttk.Label(card, text=title, style="Section.TLabel").pack(anchor="w", padx=16, pady=(12, 4))
        inner = ttk.Frame(card, padding=(16, 2, 16, 14))
        inner.pack(fill="both", expand=True)
        return inner

    def _build_settings_page(self, page):
        """「设置」页：账号、运行方式、保存位置、定时下载、软件。不常改的都放这里，下载页只留一行摘要。"""
        page.columnconfigure(0, weight=1, uniform="col")
        page.columnconfigure(1, weight=1, uniform="col")
        self.user_var = tk.StringVar()
        self.pwd_var = tk.StringVar()
        self.dir_var = tk.StringVar(value=self.settings.get("download_dir") or default_root())
        self.headless_var = tk.BooleanVar(value=bool(self.settings.get("headless", False)))
        self.keep_login_var = tk.BooleanVar(value=bool(self.settings.get("keep_login", True)))
        self.auto_clear_var = tk.BooleanVar(value=bool(self.settings.get("auto_clear_done", True)))
        self.api_var = tk.BooleanVar(value=bool(self.settings.get("api_mode", True)))
        self.r_recent = tk.StringVar(value=str(self.settings.get("report_refresh_months", 1)))
        mode = self.settings.get("folder_mode")
        if mode not in FOLDER_MODES:                       # 旧版设置只有「按年 / 月分文件夹」开关
            mode = "full" if self.settings.get("date_folders", True) else "kind"
        self.folder_mode_var = tk.StringVar(value=FOLDER_MODES[mode][0])
        # 每个目录各自记住保存方式：{目录（规范化）: 方式}；切换目录时跟着换
        self.dir_modes = {k: v for k, v in (self.settings.get("dir_modes") or {}).items() if v in FOLDER_MODES}

        # ---- 账号
        f = self._settings_card(page, "账号", 0, 0)
        f.columnconfigure(1, weight=1)
        self.accounts = [a for a in (self.settings.get("accounts") or [])
                         if isinstance(a, dict) and str(a.get("user") or "").strip()]
        ttk.Label(f, text="账号", foreground=C["label"]).grid(row=0, column=0, sticky="w", padx=(0, 10), pady=4)
        self.user_cb = ttk.Combobox(f, textvariable=self.user_var, height=15, postcommand=self._fill_accounts)
        self.user_cb.grid(row=0, column=1, sticky="ew", pady=4)
        self.user_cb.bind("<<ComboboxSelected>>", lambda e: self._pick_account(self.user_var.get()))
        self.user_cb.bind("<FocusOut>", lambda e: self._pick_account(self.user_var.get(), only_if_empty=True))
        ttk.Label(f, text="密码", foreground=C["label"]).grid(row=1, column=0, sticky="w", padx=(0, 10), pady=4)
        self.pwd_entry = ttk.Entry(f, textvariable=self.pwd_var, show="•")
        self.pwd_entry.grid(row=1, column=1, sticky="ew", pady=4)
        acc = ttk.Frame(f)
        acc.grid(row=2, column=0, columnspan=2, sticky="w", pady=(6, 0))
        self.pwd_btn = ttk.Button(acc, text="显示密码", command=self._toggle_pwd)
        self.pwd_btn.pack(side="left")
        b_save = ttk.Button(acc, text="保存账号", command=self._save_account)
        b_save.pack(side="left", padx=(8, 0))
        b_del = ttk.Button(acc, text="删除账号", command=self._delete_account)
        b_del.pack(side="left", padx=(8, 0))
        ttk.Label(f, text="可以保存多个账号，密码加密保存在本机。定时下载用哪个账号在「定时下载」里选。",
                  style="Hint.TLabel").grid(row=3, column=0, columnspan=2, sticky="w", pady=(8, 0))
        self.lock_widgets += [self.user_cb, self.pwd_entry, b_save, b_del]

        # ---- 运行方式
        f = self._settings_card(page, "运行方式", 0, 1)
        c_hl = ttk.Checkbutton(f, text="后台运行（不显示浏览器）", variable=self.headless_var)
        c_hl.grid(row=0, column=0, sticky="w", pady=2)
        r = ttk.Frame(f)
        r.grid(row=1, column=0, sticky="w", pady=2)
        c_kl = ttk.Checkbutton(r, text="记住登录状态", variable=self.keep_login_var)
        c_kl.pack(side="left")
        ttk.Label(r, text="下次打开不用重新登录", style="Hint.TLabel").pack(side="left", padx=(12, 0))
        r = ttk.Frame(f)
        r.grid(row=2, column=0, sticky="w", pady=2)
        # 接口加速：猪只转移、母猪综合查询第一份在页面上导出并核对，其余直接调用平台的导出接口
        c_api = ttk.Checkbutton(r, text="接口加速", variable=self.api_var)
        c_api.pack(side="left")
        ttk.Label(r, text="母猪综合查询、猪只转移直接调用导出接口，快几倍", style="Hint.TLabel").pack(side="left", padx=(12, 0))
        r = ttk.Frame(f)
        r.grid(row=3, column=0, sticky="w", pady=2)
        c_ac = ttk.Checkbutton(r, text="自动清除成功的任务", variable=self.auto_clear_var,
                               command=self._save_settings)
        c_ac.pack(side="left")
        ttk.Label(r, text="全部跑完后切换页签时清掉，失败的留着",
                  style="Hint.TLabel").pack(side="left", padx=(12, 0))
        f.columnconfigure(0, weight=1)
        ttk.Separator(f).grid(row=4, column=0, sticky="ew", pady=8)
        r = ttk.Frame(f)
        r.grid(row=5, column=0, sticky="w")
        ttk.Label(r, text="已下载过的整月自动跳过，但最近").pack(side="left")
        sp_r = ttk.Spinbox(r, from_=0, to=12, width=3, textvariable=self.r_recent, justify="center",
                           command=self._save_settings)
        sp_r.pack(side="left", padx=4)
        sp_r.bind("<FocusOut>", lambda e: self._save_settings())
        ttk.Label(r, text="个月仍重新下载（平台可能补录）").pack(side="left")
        ttk.Label(f, text="各下载页共用；某一次想全部重下，在该页勾「这次强制重新下载」。",
                  style="Hint.TLabel").grid(row=6, column=0, sticky="w", pady=(6, 0))
        self.lock_widgets += [c_hl, c_kl, c_api, sp_r]

        # ---- 保存位置
        # ---- 场列表（猪只转移、母猪档案、遗传性状、系谱共用）
        f = self._settings_card(page, "场列表", 1, 0, 2)
        self.farm_card = f
        f.columnconfigure(0, weight=1)
        top = ttk.Frame(f)
        top.grid(row=0, column=0, sticky="ew")
        self.fc_total = ttk.Label(top, font=self.F(10, "bold"))
        self.fc_total.pack(side="left")
        self.fc_chips = ttk.Frame(top)
        self.fc_chips.pack(side="left")
        self.fc_acct = ttk.Label(top, style="Hint.TLabel")
        self.fc_acct.pack(side="left", padx=(14, 0))
        b = ttk.Button(top, text="编辑场列表…", style="Accent.TButton", command=self._edit_farms)
        b.pack(side="right")
        self.lock_widgets.append(b)
        self.fc_names = ttk.Label(f, justify="left")
        self.fc_names.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self.fc_names.bind("<Configure>", lambda e: self.fc_names.configure(wraplength=max(200, e.width - 4)))
        ttk.Label(f, text="猪只转移、母猪档案、遗传性状、系谱共用这一份场列表；到各页签点「所在场」勾选要下载的场。"
                          "母猪综合查询的公司列表仍在它自己页签里编辑。",
                  style="Hint.TLabel").grid(row=2, column=0, sticky="w", pady=(8, 0))

        f = self._settings_card(page, "保存位置", 2, 0, 2)
        f.columnconfigure(1, weight=1)
        ttk.Label(f, text="保存到", foreground=C["label"]).grid(row=0, column=0, sticky="w", padx=(0, 10), pady=4)
        e_dir = ttk.Combobox(f, textvariable=self.dir_var, height=15, postcommand=self._fill_dir_box)
        e_dir.grid(row=0, column=1, sticky="ew", pady=4)
        e_dir.bind("<FocusOut>", self._save_dir_now)
        e_dir.bind("<Return>", self._save_dir_now)
        e_dir.bind("<<ComboboxSelected>>", lambda e: self._use_dir(self.dir_var.get()))
        self.dir_box = e_dir
        bb = ttk.Frame(f)
        bb.grid(row=0, column=2, sticky="e", padx=(8, 0), pady=4)
        b_dir = ttk.Button(bb, text="选择文件夹…", command=self._browse_dir)
        b_dir.pack(side="left")
        ttk.Button(bb, text="打开", command=self._open_dir).pack(side="left", padx=(8, 0))

        ttk.Label(f, text="常用目录", foreground=C["label"]).grid(row=1, column=0, sticky="nw", padx=(0, 10), pady=(8, 0))
        self.fav_row = ttk.Frame(f)
        self.fav_row.grid(row=1, column=1, sticky="ew", pady=(6, 0))
        self.fav_chips = []
        self._fav_w = 0
        self.fav_row.bind("<Configure>", lambda e: (e.width != self._fav_w) and (
            setattr(self, "_fav_w", e.width) or self.root.after_idle(self._flow_fav_chips)))
        bb = ttk.Frame(f)
        bb.grid(row=1, column=2, sticky="ne", padx=(8, 0), pady=(6, 0))
        self.fav_btn = ttk.Button(bb, text="☆ 加入常用", width=10, command=self._toggle_fav)
        self.fav_btn.pack(side="left")
        b_fav = ttk.Button(bb, text="管理常用…", command=self._edit_favs)
        b_fav.pack(side="left", padx=(8, 0))
        self.dir_var.trace_add("write", lambda *a: self._update_fav_btn())
        self._build_fav_chips()

        ttk.Label(f, text="保存方式", foreground=C["label"]).grid(row=2, column=0, sticky="w", padx=(0, 10), pady=(10, 0))
        r = ttk.Frame(f)
        r.grid(row=2, column=1, columnspan=2, sticky="w", pady=(10, 0))
        c_dd = ttk.Combobox(r, textvariable=self.folder_mode_var, state="readonly", width=22,
                            values=[v[0] for v in FOLDER_MODES.values()])
        c_dd.pack(side="left")
        c_dd.bind("<<ComboboxSelected>>", lambda e: (c_dd.selection_clear(), self._remember_dir_mode()))
        self.folder_hint = ttk.Label(r, text="", style="Hint.TLabel")
        self.folder_hint.pack(side="left", padx=(10, 0))
        self.folder_mode_var.trace_add("write", lambda *a: self.folder_hint.configure(
            text=FOLDER_MODES[self._folder_mode()][1]))
        ttk.Label(r, text="（每个目录各自记住）", style="Hint.TLabel").pack(side="left", padx=(10, 0))
        self.folder_hint.configure(text=FOLDER_MODES[self._folder_mode()][1])
        self.lock_widgets += [e_dir, b_dir, b_fav, c_dd]

        # ---- 定时下载
        f = self._settings_card(page, "定时下载", 3, 0)
        self.sched_desc = tk.StringVar()
        ttk.Label(f, textvariable=self.sched_desc, wraplength=self.px(480), justify="left").pack(anchor="w")
        b_sch2 = ttk.Button(f, text="修改定时下载…", command=self._edit_schedule)
        b_sch2.pack(anchor="w", pady=(8, 0))
        self.lock_widgets.append(b_sch2)

        # ---- 软件
        f = self._settings_card(page, "软件", 3, 1)
        from yz_version import __version__ as ver
        ttk.Label(f, text=f"版本 v{ver}　·　设置、账号和记录保存在本机数据文件夹（卸载重装不丢）",
                  wraplength=self.px(480), justify="left").pack(anchor="w")
        r = ttk.Frame(f)
        r.pack(anchor="w", pady=(8, 0))
        # 安装版 / 文件夹版才能小更新；源码运行用 git pull。
        # 这里自己判断（同 yz_update.app_root），不导入 yz_update：它会连带导入网络相关的库，拖慢启动
        if getattr(sys, "frozen", False) and os.path.isdir(os.path.join(os.path.dirname(sys.executable), "app")):
            self.update_btn = ttk.Button(r, text="检查更新", command=self._check_update)
            self.update_btn.pack(side="left", padx=(0, 8))
        ttk.Button(r, text="打开数据文件夹", command=lambda: _open_path(DATA_DIR)).pack(side="left")
        ttk.Button(r, text="使用说明", command=self._open_docs).pack(side="left", padx=(8, 0))
        link = ttk.Label(f, text=DOCS_URL, style="Link.TLabel", cursor="hand2")
        link.pack(anchor="w", pady=(8, 0))
        link.bind("<Button-1>", lambda e: self._open_docs())
        r = ttk.Frame(f)
        r.pack(anchor="w", pady=(10, 0))
        ttk.Label(r, text="外观").pack(side="left", padx=(0, 8))
        names = list(yz_theme.CHOICES.values())
        self.theme_var = tk.StringVar(value=yz_theme.CHOICES[self.theme_choice])
        cb = ttk.Combobox(r, textvariable=self.theme_var, values=names, state="readonly", width=8)
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: self._change_theme())
        ttk.Label(r, text="（切换后重启软件生效）", style="Hint.TLabel").pack(side="left", padx=(8, 0))
        r = ttk.Frame(f)
        r.pack(anchor="w", pady=(8, 0))
        ttk.Label(r, text="时区").pack(side="left", padx=(0, 8))
        names = [self._tz_name(m) for m, _ in clock.CHOICES]
        self.tz_var = tk.StringVar(value=self._tz_name(clock.offset()))
        cb = ttk.Combobox(r, textvariable=self.tz_var, values=names, state="readonly", width=26, height=16)
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e: self._change_tz())
        self.tz_now = ttk.Label(r, style="Hint.TLabel")
        self.tz_now.pack(side="left", padx=(8, 0))
        self._tick_tz_now()

    @staticmethod
    def _tz_name(minutes):
        name = dict(clock.CHOICES).get(minutes, "跟随电脑")
        return f"跟随电脑（{clock.label()}）" if minutes is None else name

    def _tick_tz_now(self):
        """设置页「时区」旁边显示按设定时区的现在时间，每 30 秒刷新。"""
        try:
            self.tz_now.configure(text=f"现在 {clock.now():%Y-%m-%d %H:%M}")
            self.root.after(30000, self._tick_tz_now)
        except tk.TclError:
            pass

    def _change_tz(self):
        """时区：日期按钮、日志和记录的时间、按日期建的文件夹和文件名、定时下载都按它；马上生效。"""
        name = self.tz_var.get()
        minutes = next((m for m, _ in clock.CHOICES if self._tz_name(m) == name), None)
        if minutes == clock.offset():
            return
        clock.set_offset(minutes)
        self._save_settings()
        self.tz_now.configure(text=f"现在 {clock.now():%Y-%m-%d %H:%M}")
        self._append_log(f"时区改为「{self._tz_name(minutes)}」，现在是 {clock.now():%Y-%m-%d %H:%M}")
        self._show_next_run()
        if self.sched.get("mode") == "windows" and self.sched.get("templates"):
            ok, msg = sp.register_windows_task(self.sched, __file__)          # 按新时区换算触发时间
            self._append_log("已按新时区更新 Windows 计划任务" if ok else f"更新 Windows 计划任务失败：{msg}")

    def _edit_menu(self, e):
        """输入框右键菜单。粘贴国标编码等只能用 Ctrl+V 不方便，右键也能粘贴。"""
        w = e.widget
        try:
            state = str(w.cget("state"))
        except tk.TclError:
            state = "normal"
        is_text = isinstance(w, tk.Text)
        editable = state not in ("disabled", "readonly")
        try:
            has_sel = bool(w.tag_ranges("sel")) if is_text else bool(w.selection_present())
        except tk.TclError:
            has_sel = False
        try:
            clip = bool(w.clipboard_get())
        except tk.TclError:
            clip = False
        try:
            w.focus_set()
        except tk.TclError:
            pass

        def ev(name):
            return lambda: w.event_generate(name)

        def select_all():
            if is_text:
                w.tag_add("sel", "1.0", "end-1c")
                w.mark_set("insert", "end-1c")
            else:
                w.selection_range(0, "end")
                w.icursor("end")
        m = tk.Menu(w, tearoff=False, bg=C["page"], fg=C["text"], activebackground=C["select"],
                    activeforeground=C["text"], disabledforeground=C["faint"], bd=1, relief="solid",
                    font=self.F(9))
        m.add_command(label="剪切", accelerator="Ctrl+X", command=ev("<<Cut>>"),
                      state="normal" if (has_sel and editable) else "disabled")
        m.add_command(label="复制", accelerator="Ctrl+C", command=ev("<<Copy>>"),
                      state="normal" if has_sel else "disabled")
        m.add_command(label="粘贴", accelerator="Ctrl+V", command=ev("<<Paste>>"),
                      state="normal" if (clip and editable) else "disabled")
        m.add_separator()
        m.add_command(label="全选", accelerator="Ctrl+A", command=select_all)
        if is_text and editable:
            m.add_command(label="清空", command=lambda: w.delete("1.0", "end"))
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()
        return "break"

    def _change_theme(self):
        """外观：浅色 / 深色 / 跟随系统。控件颜色是创建时定的，换主题要重启软件。"""
        choice = next((k for k, v in yz_theme.CHOICES.items() if v == self.theme_var.get()), "light")
        if choice == self.theme_choice:
            return
        self.theme_choice = choice
        self._save_settings()
        if yz_theme.resolve(choice) == THEME["name"]:
            return                                          # 实际配色没变（如「跟随系统」而系统就是浅色）
        if self.running or (self.proc and self.proc.busy()):
            messagebox.showinfo("外观", "已保存。正在下载 / 处理数据，等完成后重新打开软件生效。", parent=self.root)
            return
        if messagebox.askyesno("外观", "已保存。需要重启软件才能切换外观，现在重启吗？", parent=self.root):
            self._restart()

    def _restart(self):
        """重新打开软件（换外观用）：先存好设置，开新进程，再关掉自己。"""
        self._save_settings()
        args = [sys.executable] + (sys.argv[1:] if getattr(sys, "frozen", False) else sys.argv)
        args = [a for a in args if a != "--run-schedule"]
        try:
            kw = {"close_fds": True}
            if sys.platform.startswith("win"):
                kw["creationflags"] = 0x00000008 | 0x00000200     # DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP
            subprocess.Popen(args, cwd=os.getcwd(), **kw)
        except Exception as e:
            messagebox.showerror("外观", f"没能自动重启，请手动关闭后重新打开软件。\n\n（{e}）", parent=self.root)
            return
        self._on_close()

    def _tab_report(self, nb):
        f = ttk.Frame(nb, padding=(6, 14, 6, 2))
        nb.add(f, text=rp.TITLE)
        f.columnconfigure(1, weight=1)
        lp = {"sticky": "w", "padx": (0, 10), "pady": 3}

        ttk.Label(f, text="公司 / 场").grid(row=0, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=0, column=1, sticky="ew")
        row.columnconfigure(0, weight=1)
        orgs = self.lists[LIST_REPORT]
        self.r_org = tk.StringVar(value=self.settings.get("report_org") or (orgs[0] if orgs else rp.DEFAULT_ORG))
        self.r_org_cb = ttk.Combobox(row, textvariable=self.r_org, height=25)
        self.r_org_cb.grid(row=0, column=0, sticky="ew")
        b = ttk.Button(row, text="编辑场列表…", command=lambda: self._edit_list(LIST_REPORT))
        b.grid(row=0, column=1, padx=(8, 0))
        self.r_info = ttk.Label(row, text="", style="Hint.TLabel", width=12)
        self.r_info.grid(row=0, column=2, padx=(8, 0))
        self.lock_widgets.append(b)

        ttk.Label(f, text="日期字段").grid(row=1, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=1, column=1, sticky="w")
        saved = self.settings.get("report_fields") or ["配种日期"]
        self.rf_vars = {}
        for fld in rp.GUI_FIELDS:
            v = tk.BooleanVar(value=fld in saved)
            self.rf_vars[fld] = v
            ttk.Checkbutton(row, text=fld, variable=v).pack(side="left", padx=(0, 16))
        ttk.Label(row, text="可多选：同一日期范围，每个字段生成一个任务（平台每次只能查一个日期字段）",
                  style="Hint.TLabel").pack(side="left")

        ttk.Label(f, text="日期范围").grid(row=2, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=2, column=1, sticky="w")
        last = self.settings.get("report_last") or {}
        self.r_start = tk.StringVar(value=last.get("start", ""))
        self.r_end = tk.StringVar(value=last.get("end", ""))
        e1 = ttk.Entry(row, textvariable=self.r_start, width=12, justify="center")
        e1.pack(side="left")
        ttk.Label(row, text="至").pack(side="left", padx=6)
        e2 = ttk.Entry(row, textvariable=self.r_end, width=12, justify="center")
        e2.pack(side="left")
        for e in (e1, e2):
            e.bind("<Return>", lambda ev: self._add_report())
        ttk.Separator(row, orient="vertical").pack(side="left", fill="y", padx=12, pady=2)
        for txt, fn in [("今天", self._r_today), ("近7天", self._r_7d), ("本月", self._r_month),
                        ("上月", self._r_last_month), ("本年至今", self._r_ytd), ("去年", self._r_last_year)]:
            ttk.Button(row, text=txt, style="Chip.TButton", command=fn).pack(side="left", padx=(0, 6))

        ttk.Label(f, text="按季度").grid(row=3, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=3, column=1, sticky="w")
        self.r_year = tk.StringVar(value=str(clock.today().year))
        sp = ttk.Spinbox(row, from_=2015, to=2100, width=6, textvariable=self.r_year, justify="center",
                         command=self._update_quarter_buttons)
        sp.pack(side="left")
        sp.bind("<KeyRelease>", lambda e: self._update_quarter_buttons())
        ttk.Label(row, text="年").pack(side="left", padx=(4, 10))
        self.q_btns = {}
        for q in (1, 2, 3, 4):
            b = ttk.Button(row, text=f"{'一二三四'[q - 1]}季度", style="Chip.TButton",
                           command=lambda q=q: self._r_quarter(q))
            b.pack(side="left", padx=2)
            self.q_btns[q] = b
        self.fy_btn = ttk.Button(row, text="全年", style="Chip.TButton", command=self._r_full_year)
        self.fy_btn.pack(side="left", padx=2)
        self._update_quarter_buttons()

        ttk.Separator(f).grid(row=4, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        row = ttk.Frame(f)
        row.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        ttk.Label(row, text="含整月的范围自动按月拆开，仍超 5 万条再分段", style="Hint.TLabel").pack(side="left")
        b = ttk.Button(row, text="＋ 添加到任务列表", style="Accent.TButton", command=self._add_report)
        b.pack(side="right")
        self.r_force = tk.BooleanVar(value=False)
        c_f = ttk.Checkbutton(row, text="这次强制重新下载", variable=self.r_force)
        c_f.pack(side="right", padx=(0, 16))
        self._after_check(row, "report")
        self.lock_widgets += [b, c_f]

    def _set_range(self, s, e):
        self.r_start.set(s.isoformat())
        self.r_end.set(e.isoformat())

    def _r_today(self):
        t = clock.today()
        self._set_range(t, t)

    def _r_7d(self):
        t = clock.today()
        self._set_range(t - datetime.timedelta(days=6), t)

    def _r_month(self):
        t = clock.today()
        self._set_range(t.replace(day=1), t)

    def _r_last_month(self):
        end = clock.today().replace(day=1) - datetime.timedelta(days=1)
        self._set_range(end.replace(day=1), end)

    def _r_ytd(self):
        t = clock.today()
        self._set_range(datetime.date(t.year, 1, 1), t)

    def _r_last_year(self):
        y = clock.today().year - 1
        self._set_range(datetime.date(y, 1, 1), datetime.date(y, 12, 31))

    def _year_value(self):
        try:
            y = int(self.r_year.get().strip())
            return y if 2000 <= y <= 2100 else None
        except (ValueError, tk.TclError):
            return None

    def _quarter_bounds(self, q):
        y = self._year_value()
        if y is None:
            return None, None
        return datetime.date(y, q * 3 - 2, 1), month_last_day(y, q * 3)

    def _update_quarter_buttons(self):
        today = clock.today()
        for q, btn in self.q_btns.items():
            _, end = self._quarter_bounds(q)
            btn.state(["!disabled"] if end and today > end else ["disabled"])
        y = self._year_value()
        self.fy_btn.state(["!disabled"] if y and y <= today.year else ["disabled"])

    def _r_quarter(self, q):
        s, e = self._quarter_bounds(q)
        if s:
            self._set_range(s, e)

    def _r_full_year(self):
        y, t = self._year_value(), clock.today()
        if y:
            self._set_range(datetime.date(y, 1, 1), t if y == t.year else datetime.date(y, 12, 31))

    def _add_report(self):
        if self.running:
            return
        fields = [f for f in rp.GUI_FIELDS if self.rf_vars[f].get()]
        if not fields:
            messagebox.showwarning("提示", "请至少勾选一个日期字段")
            return
        s, e = _valid_date(self.r_start.get()), _valid_date(self.r_end.get())
        if s is None or e is None:
            messagebox.showwarning("提示", "日期格式应为 YYYY-MM-DD，例如 2026-10-01")
            return
        if s > e:
            messagebox.showwarning("提示", "开始日期不能晚于结束日期")
            return
        orgs = self._parse_farms(self.r_org.get(), LIST_REPORT)
        if not orgs:
            messagebox.showwarning("提示", "请选择或输入公司 / 场（场列表为空时请先点「编辑场列表…」）")
            return
        today = clock.today()
        if s > today:
            messagebox.showwarning("提示", "开始日期在今天之后，还没有数据")
            return
        if e > today:
            e = today                                   # 未来的日期没有数据：只下载到今天
        pieces = sp.month_pieces(s, e)                  # 含完整月就按月拆开，避免超过 5 万条
        total = len(orgs) * len(fields) * len(pieces)
        if total > 60 and not messagebox.askyesno("确认", f"将生成 {total} 个任务，确定添加吗？"):
            return
        force = bool(self.r_force.get())
        self._apply_refresh_months()
        added = dup = skipped = 0
        for org in orgs:
            for fld in fields:
                for a, b in pieces:
                    r = self._add_report_task(org, fld, a, b, force)
                    if r == "skip":
                        skipped += 1
                    elif r:
                        added += 1
                    else:
                        dup += 1
        self._remember_farms(LIST_REPORT, orgs)
        self._after_add(added, dup)
        extra = []
        if len(pieces) > 1:
            extra.append(f"{s} ~ {e} 已按月拆成 {len(pieces)} 段")
        if skipped:
            extra.append(f"{skipped} 个整月以前已下载，已跳过")
        if extra:
            self.status_var.set(self.status_var.get() + f"（{'；'.join(extra)}）")
        if force:
            self.r_force.set(False)                     # 强制只对这一次添加有效，避免下次忘了关

    def _apply_refresh_months(self):
        try:
            n = min(max(int(self.r_recent.get()), 0), 12)
        except (ValueError, tk.TclError):
            n = 1
        rp.CONFIG["REFRESH_RECENT_MONTHS"] = n
        tr.CONFIG["REFRESH_RECENT_MONTHS"] = n
        return n

    def _add_report_task(self, org, fld, a, b, force=False, account=None):
        """添加一个母猪综合查询任务。返回 True = 新添加；False = 列表里已有；"skip" = 以前已下载过，标为跳过。
        先按当前「保存到」目录检查是否已下载过（整月、且不是最近要刷新的月份才跳过）。"""
        tag = f"{a:%Y年%m月}" if sp.is_full_month(a, b) else f"{a} ~ {b}"
        t, new = self._add("report", f"{org} · {fld}  {tag}", account=account or self._acct_for("report", LIST_REPORT, org),
                           org=org, field=fld,
                           start=a.isoformat(), end=b.isoformat())
        if not new and not (force and t["state"] == "skip"):
            return False
        info = None
        if not force:
            rp.CONFIG["DOWNLOAD_DIR"] = self._kind_dir(self.dir_var.get().strip() or default_root(), "report")
            self._apply_folder_config()
            info = rp.skip_info(rp.make_group(fld, a.isoformat(), b.isoformat(), org))
        if info:
            path, n = info
            t.update(state="skip", path=path, n=None, count="" if n is None else f"{n:,}",
                     note="以前已下载；勾选「强制重新下载」可重下")
            self._render(t)
            return "skip"
        if t["state"] == "skip":                        # 强制：把之前标为跳过的任务改回等待
            t.update(state="wait", path="", count="", note="")
            self._render(t)
        return True

    # ---------------------------------------------------------------- 猪只转移
    def _tab_transfer(self, nb):
        today = clock.today()
        last = self.settings.get("transfer_last") or {}
        f = ttk.Frame(nb, padding=(6, 14, 6, 2))
        nb.add(f, text=tr.TITLE)
        f.columnconfigure(1, weight=1)
        lp = {"sticky": "w", "padx": (0, 10), "pady": 3}

        ttk.Label(f, text="查询场").grid(row=0, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=0, column=1, sticky="ew")
        row.columnconfigure(0, weight=1)
        lf = last.get("farm") if last.get("farm") not in (None, "", "当前场") else ""
        farms = self.lists[LIST_TRANSFER]
        self.t_farm = tk.StringVar(value=lf or (farms[0] if farms else ""))
        self.t_farm_cb = ttk.Combobox(row, textvariable=self.t_farm, height=25)
        self.t_farm_cb.grid(row=0, column=0, sticky="ew")
        self._make_picker(self.t_farm_cb, self.t_farm, LIST_TRANSFER)
        b = ttk.Button(row, text="场列表设置 ›", style="Link.TButton", command=self._goto_farm_settings)
        b.grid(row=0, column=1, padx=(8, 0))
        self.t_info = ttk.Label(row, text="", style="Hint.TLabel", width=12)
        self.t_info.grid(row=0, column=2, padx=(8, 0))
        self.lock_widgets.append(b)

        # 转出场 / 转入场：默认都不限 = 查询场的全部转入和转出；（查询场）= 和每个任务的查询场一样
        ttk.Label(f, text="转出 / 转入").grid(row=1, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=1, column=1, sticky="w")
        self.t_out, self.t_in = tk.StringVar(value=IO_ANY), tk.StringVar(value=IO_ANY)
        self.t_io_boxes = []
        for txt, v, other in (("转出场", self.t_out, self.t_in), ("转入场", self.t_in, self.t_out)):
            ttk.Label(row, text=txt).pack(side="left", padx=(0 if txt == "转出场" else 16, 6))
            cb = ttk.Combobox(row, textvariable=v, width=14, height=25)
            # 下拉里不列出另一个框已选的场：转出场和转入场不能是同一个
            cb.configure(postcommand=lambda cb=cb, other=other: cb.configure(values=self._io_choices(other.get())))
            cb.pack(side="left")
            self.t_io_boxes.append(cb)
            self.lock_widgets.append(cb)
        self.t_io_chips = {}
        for i, (txt, o, n) in enumerate((("全部", IO_ANY, IO_ANY), ("只看转出", tr.QUERY_FARM, IO_ANY),
                                         ("只看转入", IO_ANY, tr.QUERY_FARM))):
            b = ttk.Button(row, text=txt, style="Chip.TButton",
                           command=lambda o=o, n=n: (self.t_out.set(o), self.t_in.set(n)))
            b.pack(side="left", padx=(12 if i == 0 else 6, 0))
            self.t_io_chips[(o, n)] = b
            self.lock_widgets.append(b)
        self.t_io_hint = ttk.Label(row, text="", style="Hint.TLabel")
        self.t_io_hint.pack(side="left", padx=(12, 0))
        self.t_out.trace_add("write", lambda *a: self._io_exclusive(self.t_out, self.t_in))
        self.t_in.trace_add("write", lambda *a: self._io_exclusive(self.t_in, self.t_out))
        for v in (self.t_out, self.t_in, self.t_farm):
            v.trace_add("write", lambda *a: self._show_io())
        self._show_io()

        ttk.Label(f, text="转移年月").grid(row=2, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=2, column=1, sticky="w")

        def ym(y, m):
            yv, mv = tk.StringVar(value=str(y)), tk.StringVar(value=f"{m}月")
            ttk.Spinbox(row, from_=2015, to=2100, width=6, textvariable=yv, justify="center").pack(side="left")
            ttk.Label(row, text="年").pack(side="left", padx=(4, 6))
            ttk.Combobox(row, textvariable=mv, values=MONTHS, state="readonly", width=6,
                         justify="center").pack(side="left")
            return yv, mv

        self.y1, self.m1 = ym(last.get("y1") or today.year, last.get("m1") or today.month)
        ttk.Label(row, text="至").pack(side="left", padx=12)
        self.y2, self.m2 = ym(last.get("y2") or today.year, last.get("m2") or today.month)
        self.range_lbl = ttk.Label(row, text="", style="Hint.TLabel")
        self.range_lbl.pack(side="left", padx=(16, 0))
        for v in (self.y1, self.m1, self.y2, self.m2):
            v.trace_add("write", lambda *a: self._show_range())

        ttk.Label(f, text="快捷").grid(row=3, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=3, column=1, sticky="w")
        for txt, fn in [("本月", self._t_this_month), ("上月", self._t_last_month), ("近3个月", self._t_3m),
                        ("本年至今", self._t_ytd), ("去年全年", self._t_last_year)]:
            ttk.Button(row, text=txt, style="Chip.TButton", command=fn).pack(side="left", padx=(0, 6))
        ttk.Separator(row, orient="vertical").pack(side="left", fill="y", padx=8, pady=2)
        self.tq_btns = {}
        for q in (1, 2, 3, 4):
            b = ttk.Button(row, text=f"{'一二三四'[q - 1]}季度", style="Chip.TButton",
                           command=lambda q=q: self._t_quarter(q))
            b.pack(side="left", padx=(0, 4))
            self.tq_btns[q] = b
        ttk.Label(row, text="（按起始年份；未过完的季度不可选）", style="Hint.TLabel").pack(side="left", padx=(2, 0))

        row = ttk.Frame(f)
        row.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        self.split_var = tk.BooleanVar(value=bool(self.settings.get("split_month", True)))
        ttk.Checkbutton(row, text="按月拆分（每个月一个任务、一个文件夹；数据多时更稳）",
                        variable=self.split_var).pack(side="left")
        b = ttk.Button(row, text="＋ 添加到任务列表", style="Accent.TButton", command=self._add_transfer)
        b.pack(side="right")
        self.t_force = tk.BooleanVar(value=False)
        c_tf = ttk.Checkbutton(row, text="这次强制重新检查", variable=self.t_force)
        c_tf.pack(side="right", padx=(0, 16))
        self.lock_widgets.append(c_tf)
        self._after_check(row, "transfer")
        self.lock_widgets.append(b)
        self._show_range()

    def _io_choices(self, exclude=""):
        ex = exclude.strip()
        return [c for c in [IO_ANY, tr.QUERY_FARM] + [f["name"] for f in self.farms] if c == IO_ANY or c != ex]

    def _io_exclusive(self, changed, other):
        """转出场和转入场选成同一个时，把另一个改回「不限」（查询场只有一个时，（查询场）和这个场名也算同一个）。"""
        a, b = changed.get().strip(), other.get().strip()
        if a in tr.ALL_VALUES or b in tr.ALL_VALUES:
            return
        farms = self._parse_farms(self.t_farm.get(), LIST_TRANSFER) if hasattr(self, "t_farm") else []
        fm = farms[0] if len(farms) == 1 else None
        same = a == b or (fm is not None and tr.resolve_inout(fm, a) == tr.resolve_inout(fm, b))
        if same:
            other.set(IO_ANY)

    def _io_values(self):
        """界面上的转出场、转入场（不限 → ""）。"""
        return tuple("" if v.get().strip() in tr.ALL_VALUES else v.get().strip() for v in (self.t_out, self.t_in))

    def _show_io(self):
        out, inn = self._io_values()
        key = (out or IO_ANY, inn or IO_ANY)
        for k, b in getattr(self, "t_io_chips", {}).items():
            b.configure(style="ChipOn.TButton" if k == key else "Chip.TButton")
        if not out and not inn:
            text = "不限 = 查询场的全部转入和转出"
        elif out == inn:
            text = "转出场和转入场不能相同"
        else:
            farms = self._parse_farms(self.t_farm.get(), LIST_TRANSFER) if hasattr(self, "t_farm") else []
            fm = farms[0] if len(farms) == 1 else "查询场"
            text = f"例：{fm} → " + (tr.inout_tag(fm, out, inn) if fm != "查询场" else
                                     tr.inout_tag("查询场", out.replace(tr.QUERY_FARM, "查询场"),
                                                  inn.replace(tr.QUERY_FARM, "查询场")))
        if hasattr(self, "t_io_hint"):
            self.t_io_hint.configure(text=text)

    # ---------------------------------------------------------------- 组合任务
    COMBOS = [("gilt", "转群个体性能", "转移 + 生长性能 + 育种值")]

    def _build_combo_page(self, page):
        """「组合任务」页：左边组合任务列表（可收起，以后继续往 COMBOS 里加）；右边上面是设置，下面是本页的
        任务与步骤、运行日志、进度和开始 / 停止。组合任务在本页运行，不进「数据下载」页的任务列表。"""
        page.columnconfigure(1, weight=1)
        page.rowconfigure(0, weight=1)
        self.combo_tasks = []
        self.combo_running = False
        self.cg_side = self._card(page)
        self.cg_side.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        self._combo_side(bool(self.settings.get("combo_side_open", True)))
        right = ttk.Frame(page, style="Window.TFrame")
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(1, weight=1)
        c1 = self._card(right)
        c1.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        self._combo_gilt(c1)
        c2 = self._card(right)
        c2.grid(row=1, column=0, sticky="nsew")
        self._combo_run_card(c2)

    def _combo_side(self, opened):
        """侧边栏：展开时列出组合任务；收起时只留一条窄边（» 和当前组合任务名）。"""
        self.cg_side_open = opened
        for w in self.cg_side.winfo_children():
            w.destroy()
        toggle = lambda: (self._combo_side(not self.cg_side_open), self._save_settings())    # noqa: E731
        if not opened:
            ttk.Button(self.cg_side, text="»", style="Zoom.TButton", width=3, command=toggle).pack(
                padx=6, pady=(10, 8))
            tk.Label(self.cg_side, text="\n".join(self.COMBOS[0][1]), bg=C["seg"], fg=C["accent"],
                     font=self.F(9, "bold"), padx=6, pady=6).pack(padx=6)
            return
        top = ttk.Frame(self.cg_side)
        top.pack(fill="x", padx=(16, 8), pady=(10, 6))
        ttk.Label(top, text="组合任务", style="Section.TLabel").pack(side="left")
        ttk.Button(top, text="«", style="Zoom.TButton", width=3, command=toggle).pack(side="right")
        for key, title, sub in self.COMBOS:
            fr = tk.Frame(self.cg_side, bg=C["seg"], padx=14, pady=8)
            fr.pack(fill="x", padx=10, pady=2)
            tk.Label(fr, text=title, bg=C["seg"], fg=C["accent"], font=self.F(10, "bold"), anchor="w").pack(fill="x")
            tk.Label(fr, text=sub, bg=C["seg"], fg=C["muted"], font=self.F(9), anchor="w").pack(fill="x")
        fr = tk.Frame(self.cg_side, bg=C["card"], padx=14, pady=8)
        fr.pack(fill="x", padx=10, pady=2)
        tk.Label(fr, text="＋ 更多组合任务", bg=C["card"], fg=C["muted"], font=self.F(10), anchor="w").pack(fill="x")
        tk.Label(fr, text="以后陆续添加", bg=C["card"], fg=C["muted"], font=self.F(9), anchor="w").pack(fill="x")
        ttk.Label(self.cg_side, text="", width=24).pack()

    def _combo_gilt(self, card):
        last = self.settings.get("gilt_last") or {}
        today = clock.today()
        hd = ttk.Frame(card)
        hd.pack(fill="x", padx=16, pady=(12, 2))
        ttk.Label(hd, text="转群个体性能：转移 + 生长性能 + 育种值", style="Section.TLabel").pack(side="left")
        self.cg_fold_btn = ttk.Button(hd, text="收起设置 ▴", style="Link.TButton", command=self._combo_fold)
        self.cg_fold_btn.pack(side="right")
        self.cg_desc = ttk.Label(card, text="每月从某类场（如后备场）转到所选转入场（母猪场、公猪站等）的个体，查询生长性能和育种值，按国标编码合并成一张表导出",
                                 style="Hint.TLabel")
        self.cg_desc.pack(anchor="w", padx=16, pady=(0, 6))
        f = ttk.Frame(card, padding=(16, 4, 16, 12))
        f.pack(fill="both", expand=True)
        self.cg_form = f
        self.cg_summary = ttk.Label(card, text="", style="Hint.TLabel")
        f.columnconfigure(1, weight=1)
        lp = {"sticky": "w", "padx": (0, 10), "pady": 3}

        ttk.Label(f, text="转入场").grid(row=0, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=0, column=1, sticky="ew", pady=3)
        row.columnconfigure(0, weight=1)
        sows = [x["name"] for x in self.farms if "母猪场" in x["types"]]
        self.cg_farm = tk.StringVar(value=last.get("farm") or ("、".join(sows) if sows else ""))
        self.cg_farm_cb = ttk.Combobox(row)
        self.cg_farm_cb.configure(textvariable=self.cg_farm)
        self.cg_farm_cb.grid(row=0, column=0, sticky="ew")
        self._make_picker(self.cg_farm_cb, self.cg_farm, LIST_TRANSFER)
        b = ttk.Button(row, text="场列表设置 ›", style="Link.TButton", command=self._goto_farm_settings)
        b.grid(row=0, column=1, padx=(8, 0))
        self.cg_info = ttk.Label(row, text="", style="Hint.TLabel", width=12)
        self.cg_info.grid(row=0, column=2, padx=(8, 0))
        self.lock_widgets.append(b)

        ttk.Label(f, text="来源").grid(row=1, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=1, column=1, sticky="w", pady=3)
        ttk.Label(row, text="转出场类型").pack(side="left", padx=(0, 6))
        self.cg_src = tk.StringVar(value=last.get("src_type") or cg.DEFAULT_SRC_TYPE)
        cb = ttk.Combobox(row, textvariable=self.cg_src, state="readonly", width=12)
        cb.configure(postcommand=lambda: cb.configure(values=list(self.farm_types)))
        cb.pack(side="left")
        self.lock_widgets.append(cb)
        self.cg_src_hint = ttk.Label(row, text="", style="Hint.TLabel")
        self.cg_src_hint.pack(side="left", padx=(12, 0))

        ttk.Label(f, text="转移年月").grid(row=2, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=2, column=1, sticky="w", pady=3)
        d = today.replace(day=1) - datetime.timedelta(days=1)          # 默认上个月

        def ym(y, m):
            yv, mv = tk.StringVar(value=str(y)), tk.StringVar(value=f"{m}月")
            ttk.Spinbox(row, from_=2015, to=2100, width=6, textvariable=yv, justify="center").pack(side="left")
            ttk.Label(row, text="年").pack(side="left", padx=(4, 6))
            ttk.Combobox(row, textvariable=mv, values=MONTHS, state="readonly", width=6,
                         justify="center").pack(side="left")
            return yv, mv
        self.cg_y1, self.cg_m1 = ym(last.get("y1") or d.year, last.get("m1") or d.month)
        ttk.Label(row, text="至").pack(side="left", padx=12)
        self.cg_y2, self.cg_m2 = ym(last.get("y2") or d.year, last.get("m2") or d.month)
        ttk.Label(row, text="每月一个结果文件", style="Hint.TLabel").pack(side="left", padx=(16, 0))

        ttk.Label(f, text="快捷").grid(row=3, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=3, column=1, sticky="w", pady=3)

        def set_ym(y1, m1, y2, m2):
            self.cg_y1.set(str(y1)); self.cg_m1.set(f"{m1}月"); self.cg_y2.set(str(y2)); self.cg_m2.set(f"{m2}月")
        t = today
        lm = t.replace(day=1) - datetime.timedelta(days=1)
        m3 = (lm.replace(day=1) - datetime.timedelta(days=1)).replace(day=1) - datetime.timedelta(days=1)
        for txt, args in (("上月", (lm.year, lm.month, lm.year, lm.month)),
                          ("近3个月", (m3.year, m3.month, lm.year, lm.month)),
                          ("本年至今", (t.year, 1, t.year, t.month)),
                          ("去年全年", (t.year - 1, 1, t.year - 1, 12))):
            ttk.Button(row, text=txt, style="Chip.TButton", command=lambda a=args: set_ym(*a)).pack(
                side="left", padx=(0, 6))
        ttk.Label(row, text="（近3个月 = 最近 3 个整月）", style="Hint.TLabel").pack(side="left", padx=(4, 0))

        ttk.Label(f, text="合并内容").grid(row=4, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=4, column=1, sticky="w", pady=3)
        self.cg_growth = tk.BooleanVar(value=last.get("growth", True))
        self.cg_ebv = tk.BooleanVar(value=last.get("ebv", True))
        traits = list(gn.TRAITS)
        self.cg_trait = tk.StringVar(value=last.get("trait") if last.get("trait") in traits else gn.DEFAULT_TRAIT)
        ttk.Checkbutton(row, text="生长性能", variable=self.cg_growth).pack(side="left")
        ttk.Combobox(row, textvariable=self.cg_trait, values=traits, state="readonly", width=12).pack(
            side="left", padx=(6, 0))
        ttk.Checkbutton(row, text="育种值", variable=self.cg_ebv).pack(side="left", padx=(20, 0))
        ttk.Label(row, text="按国标编码查询（超过 400 个自动分批）；同一个体取最新一条", style="Hint.TLabel").pack(
            side="left", padx=(14, 0))

        ttk.Label(f, text="输出").grid(row=5, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=5, column=1, sticky="w", pady=3)
        fmts = {"rds": "R 文件（.rds）", "csv": "CSV 文件（.csv）", "xlsx": "Excel 文件（.xlsx）"}
        self.cg_fmt_names = fmts
        self.cg_fmt = tk.StringVar(value=fmts.get(last.get("fmt") or gilt_fmt(), fmts["rds"]))
        cb = ttk.Combobox(row, textvariable=self.cg_fmt, values=list(fmts.values()), state="readonly", width=16)
        cb.pack(side="left")
        self.lock_widgets.append(cb)
        self.cg_raw = tk.BooleanVar(value=last.get("keep_raw", True))
        c = ttk.Checkbutton(row, text="复制原始数据到「原始数据」文件夹", variable=self.cg_raw)
        c.pack(side="left", padx=(16, 0))
        self.lock_widgets.append(c)
        self.cg_out = ttk.Label(f, text="", style="Hint.TLabel")
        self.cg_out.grid(row=6, column=1, sticky="w", pady=(0, 3))

        bot = ttk.Frame(f)
        bot.grid(row=7, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        ttk.Label(bot, text="每个月一个任务，分步骤显示在下面，在本页运行；定时下载：在「设置 › 定时下载」里用当前任务列表生成模板",
                  style="Hint.TLabel").pack(side="left")
        b = ttk.Button(bot, text="＋ 添加任务", style="Accent.TButton", command=self._add_gilt)
        b.pack(side="right")
        self.lock_widgets.append(b)
        for v in (self.cg_y1, self.cg_m1, self.cg_y2, self.cg_m2, self.cg_growth, self.cg_ebv, self.cg_src,
                  self.cg_farm, self.cg_fmt, self.cg_raw):
            v.trace_add("write", lambda *a: self._gilt_refresh())
        self._gilt_refresh()

    def _gilt_ym(self):
        try:
            y1, y2 = int(self.cg_y1.get()), int(self.cg_y2.get())
            m1, m2 = MONTHS.index(self.cg_m1.get()) + 1, MONTHS.index(self.cg_m2.get()) + 1
        except (ValueError, tk.TclError):
            return None
        if not (2000 <= y1 <= 2100 and 2000 <= y2 <= 2100) or (y1, m1) > (y2, m2):
            return None
        return y1, m1, y2, m2

    def _gilt_src_farms(self, src_type=None):
        t = (src_type or self.cg_src.get()).strip()
        return [x["name"] for x in self.farms if t in x["types"]]

    def _gilt_fmt(self):
        rev = {v: k for k, v in getattr(self, "cg_fmt_names", {}).items()}
        return rev.get(self.cg_fmt.get(), gilt_fmt()) if hasattr(self, "cg_fmt") else gilt_fmt()

    def _gilt_dest(self, farms):
        """转入场的类型说明（用在任务名、文件名里）：所选场共同的类型；没有共同类型时列出各场类型。"""
        types = [next((f["types"] for f in self.farms if f["name"] == n), []) for n in farms]
        if not types:
            return "转入场"
        common = [t for t in self.farm_types if all(t in ts for ts in types)] + \
                 [t for t in types[0] if all(t in ts for ts in types) and t not in self.farm_types]
        if common:
            return common[0]
        firsts = list(dict.fromkeys(ts[0] for ts in types if ts))
        return "、".join(firsts[:3]) if firsts else "转入场"

    def _gilt_refresh(self):
        """来源场提示、已选场数、输出文件名、最近结果。"""
        if not hasattr(self, "cg_out"):
            return
        src = self._gilt_src_farms()
        self.cg_src_hint.configure(text=("当前包括：" + "、".join(src[:6]) + (" 等" if len(src) > 6 else "")
                                         + "（按场列表的类型，新加的场自动包括）") if src
                                   else f"场列表里还没有「{self.cg_src.get()}」类型的场：到「设置 › 场列表」设置类型")
        sel = self._parse_farms(self.cg_farm.get(), LIST_TRANSFER) if self.cg_farm.get().strip() else []
        self.cg_info.configure(text=f"已选 {len(sel)} / {len(self.farms)}")
        ym = self._gilt_ym()
        t = cg.make_task("2000-01-01", "2000-01-31", [], [], src_type=self.cg_src.get(), growth=self.cg_growth.get(),
                         ebv=self.cg_ebv.get(), fmt=self._gilt_fmt(), dest=self._gilt_dest(sel))
        base = os.path.basename(cg.out_path(t, "x"))
        if ym:
            y1, m1, y2, m2 = ym
            a, b = base.replace("2000-01", f"{y1}-{m1:02d}"), base.replace("2000-01", f"{y2}-{m2:02d}")
            stem, ext = os.path.splitext(a)
            name = a if a == b else f"{stem} … {y2}-{m2:02d}{ext}"
            where = f"存到「{cg.TITLE}」文件夹" + ("，原始数据在其中的「原始数据」" if self.cg_raw.get() else "")
            self.cg_out.configure(text=f"{name} · {where}")
        else:
            self.cg_out.configure(text="请正确填写起止年月")
        if hasattr(self, "cg_summary") and self.cg_summary.winfo_manager():
            self.cg_summary.configure(text=self._gilt_summary())

    def _combo_fold(self):
        """收起 / 展开设置：运行时收起，让任务列表和日志更大。"""
        if self.cg_form.winfo_manager():
            self.cg_form.pack_forget()
            self.cg_desc.pack_forget()
            self.cg_summary.configure(text=self._gilt_summary())
            self.cg_summary.pack(anchor="w", padx=16, pady=(0, 12))
            self.cg_fold_btn.configure(text="展开设置 ▾")
        else:
            self.cg_summary.pack_forget()
            self.cg_desc.pack(anchor="w", padx=16, pady=(0, 6))
            self.cg_form.pack(fill="both", expand=True)
            self.cg_fold_btn.configure(text="收起设置 ▴")

    def _gilt_summary(self):
        ym = self._gilt_ym()
        rng = "" if not ym else (f"{ym[0]}-{ym[1]:02d}" + ("" if ym[:2] == ym[2:] else f" ~ {ym[2]}-{ym[3]:02d}"))
        n = len(self._parse_farms(self.cg_farm.get(), LIST_TRANSFER)) if self.cg_farm.get().strip() else 0
        parts = " + ".join(x for x, on in (("生长", self.cg_growth.get()), ("育种值", self.cg_ebv.get())) if on)
        sel = self._parse_farms(self.cg_farm.get(), LIST_TRANSFER) if self.cg_farm.get().strip() else []
        return (f"{self.cg_src.get()} → {self._gilt_dest(sel)}（{n} 个转入场） · {rng} · {parts} · "
                f"{self.cg_fmt.get()}")

    def _combo_run_card(self, card):
        hd = ttk.Frame(card)
        hd.pack(fill="x", padx=16, pady=(12, 6))
        ttk.Label(hd, text="任务与步骤", style="Section.TLabel").pack(side="left")
        self.cg_count = ttk.Label(hd, text="", style="Hint.TLabel")
        self.cg_count.pack(side="left", padx=(10, 0))
        for txt, fn in (("清空列表", self._combo_clear_all), ("清除已完成", self._combo_clear_done),
                        ("删除选中", self._combo_delete)):
            b = ttk.Button(hd, text=txt, style="Link.TButton", command=fn)
            b.pack(side="right", padx=(8, 0))
            self.lock_widgets.append(b)
        # 窗口矮时先保证下面的开始 / 停止和日志看得见：从下往上 pack，任务列表最后占剩下的空间
        bot = ttk.Frame(card)
        bot.pack(side="bottom", fill="x", padx=16, pady=(0, 12))
        box = ttk.Frame(card)
        box.pack(side="bottom", fill="x", padx=16, pady=(4, 6))
        lg = ttk.Frame(card)
        lg.pack(side="bottom", fill="x", padx=16, pady=(8, 0))
        body = ttk.Frame(card)
        body.pack(fill="both", expand=True, padx=16)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        tv = ttk.Treeview(body, columns=("st", "n", "t", "res"), show="tree headings", height=6)
        tv.heading("#0", text="任务 / 步骤", anchor="w")
        tv.column("#0", width=self.px(340), stretch=False)
        for c, h, w in (("st", "状态", 90), ("n", "数量", 90), ("t", "耗时", 80), ("res", "结果 / 说明（双击打开）", 360)):
            tv.heading(c, text=h, anchor="w")
            tv.column(c, width=self.px(w), anchor="w", stretch=c == "res")
        for st, col in (("ok", C["success"] if "success" in C else C["accent"]), ("fail", C["danger"]),
                        ("start", C["accent"])):
            tv.tag_configure(st, foreground=col)
        tv.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(body, orient="vertical", command=tv.yview)
        sb.grid(row=0, column=1, sticky="ns")
        tv.configure(yscrollcommand=sb.set)
        tv.bind("<Double-1>", self._combo_open)
        self.cg_tree = tv
        # 运行日志：和「数据下载」页一样，平时收成一行（只显示最新一条），点「运行日志 ▸」展开全部
        self.cg_log_toggle = ttk.Label(lg, text="运行日志 ▸", style="Section.TLabel", cursor="hand2")
        self.cg_log_toggle.pack(side="left")
        ttk.Button(lg, text="打开日志文件", style="Link.TButton", command=lambda: _open_path(LOG_PATH)).pack(side="right")
        ttk.Button(lg, text="清空", style="Link.TButton", command=self._combo_log_clear).pack(side="right", padx=(0, 8))
        self.cg_log_last = ttk.Label(lg, text="", style="Hint.TLabel", cursor="hand2", width=1)
        self.cg_log_last.pack(side="left", padx=(12, 8), fill="x", expand=True)
        for w in (self.cg_log_toggle, self.cg_log_last):
            w.bind("<Button-1>", lambda e: self._combo_log_toggle())
        self.cg_log_box = box
        box.columnconfigure(0, weight=1)
        self.cg_log = tk.Text(box, height=5, state="disabled", wrap="word", relief="flat", borderwidth=0,
                              background=self.log_text.cget("background"), foreground=self.log_text.cget("foreground"),
                              font=self.log_text.cget("font"), padx=6, pady=4)
        self.cg_log.grid(row=0, column=0, sticky="ew")
        for tag in ("time", "err", "warn", "ok", "head"):
            try:
                self.cg_log.tag_configure(tag, **{k: self.log_text.tag_cget(tag, k) for k in ("foreground",)
                                                  if self.log_text.tag_cget(tag, k)})
            except tk.TclError:
                pass
        lsb = ttk.Scrollbar(box, orient="vertical", command=self.cg_log.yview)
        lsb.grid(row=0, column=1, sticky="ns")
        self.cg_log.configure(yscrollcommand=lsb.set)
        self.cg_log_pack = box.pack_info()
        box.pack_forget()                                # 默认收起
        self.cg_prog = ttk.Progressbar(bot, maximum=1, value=0, length=self.px(240))
        self.cg_prog.pack(side="left")
        self.cg_status = ttk.Label(bot, text="还没有任务：在上面选好条件，点「＋ 添加任务」")
        self.cg_status.pack(side="left", padx=(10, 0))
        self.cg_start = ttk.Button(bot, text="▶ 开始运行", style="Big.Accent.TButton", command=self._start_combo)
        self.cg_start.pack(side="right")
        self.cg_stop = ttk.Button(bot, text="停止", command=self._stop)
        self.cg_stop.pack(side="right", padx=(0, 8))
        self.cg_stop.state(["disabled"])
        self.lock_widgets.append(self.cg_start)
        self._combo_count()

    # ---- 组合任务列表
    STEP_TEXT = {"wait": "○ 等待", "start": "● 进行中", "ok": "✓ 完成", "fail": "✗ 失败", "skip": "– 跳过",
                 "stopped": "■ 已停止", "cancel": "– 未运行", "empty": "○ 无数据"}

    def _combo_row(self, t):
        st = t["state"]
        return (self.STEP_TEXT.get(st, st), t.get("count", ""), t.get("elapsed", ""), t.get("note", ""))

    def _combo_render(self, t, step=None):
        tv = self.cg_tree
        if step is None:
            if tv.exists(t["iid"]):
                tv.item(t["iid"], values=self._combo_row(t), tags=(t["state"],))
            return
        iid = f"{t['iid']}:{step['key']}"
        if tv.exists(iid):
            tv.item(iid, values=self._combo_row(step), tags=(step["state"],))

    def _combo_new_steps(self, t):
        t["steps"] = [{"key": k, "label": lab, "state": "wait", "count": "", "elapsed": "", "note": "", "path": ""}
                      for k, lab in cg.steps(self._payload(t))]

    def _combo_add(self, params, desc, account=None):
        account = (account or self._current_account()).strip()
        key = ("gilt",) + tuple(sorted(params.items())) + (("account", account),)
        old = next((t for t in self.combo_tasks if t["key"] == key), None)
        if old is not None:
            return old, False
        t = dict(params, kind="gilt", key=key, desc=desc, state="wait", count="", elapsed="", note="", path="",
                 account=account)
        self._combo_new_steps(t)
        t["iid"] = self.cg_tree.insert("", "end", text=desc, values=self._combo_row(t), open=True, tags=("wait",))
        for stp in t["steps"]:
            self.cg_tree.insert(t["iid"], "end", iid=f"{t['iid']}:{stp['key']}", text=stp["label"],
                                values=self._combo_row(stp), tags=("wait",))
        self.combo_tasks.append(t)
        self._combo_count()
        return t, True

    def _combo_count(self):
        if not hasattr(self, "cg_count"):
            return
        n = len(self.combo_tasks)
        ok = sum(t["state"] == "ok" for t in self.combo_tasks)
        self.cg_count.configure(text=f"共 {n} 个任务 · 已完成 {ok}" if n else "")
        if not self.combo_running and hasattr(self, "cg_status"):
            self.cg_status.configure(text=f"{n} 个任务待运行" if any(t["state"] != "ok" for t in self.combo_tasks)
                                     else ("全部完成" if n else "还没有任务：在上面选好条件，点「＋ 添加任务」"))

    def _combo_remove(self, tasks):
        for t in tasks:
            if self.cg_tree.exists(t["iid"]):
                self.cg_tree.delete(t["iid"])
            self.combo_tasks.remove(t)
        self._combo_count()

    def _combo_delete(self):
        if self.running:
            return
        sel = {i.split(":")[0] for i in self.cg_tree.selection()}
        self._combo_remove([t for t in self.combo_tasks if t["iid"] in sel])

    def _combo_clear_done(self):
        if not self.running:
            self._combo_remove([t for t in self.combo_tasks if t["state"] in ("ok", "empty")])

    def _combo_clear_all(self):
        if not self.running:
            self._combo_remove(list(self.combo_tasks))

    def _combo_open(self, e):
        iid = self.cg_tree.identify_row(e.y)
        if not iid:
            return
        tid, _, key = iid.partition(":")
        t = next((x for x in self.combo_tasks if x["iid"] == tid), None)
        if t is None:
            return
        item = next((x for x in t["steps"] if x["key"] == key), None) if key else t
        p = (item or {}).get("path")
        if p and os.path.exists(p):
            _open_path(p)

    def _combo_log(self, line):
        self._append_log(line)                            # 同时写进总日志和日志文件
        full = f"[{clock.now().strftime('%H:%M:%S')}] "
        tag = ()
        if re.search(r"失败|错误|异常|超时", line):
            tag = ("err",)
        elif re.search(r"警告|无数据|提示", line):
            tag = ("warn",)
        elif re.search(r"已导出|完成|成功", line):
            tag = ("ok",)
        elif line.startswith("----") or line.startswith("===="):
            tag = ("head",)
        if hasattr(self, "cg_log_last"):
            self.cg_log_last.configure(text=full + line)
        self.cg_log.configure(state="normal")
        self.cg_log.insert("end", full, ("time",))
        self.cg_log.insert("end", line + "\n", tag)
        if int(self.cg_log.index("end-1c").split(".")[0]) > 3000:
            self.cg_log.delete("1.0", "500.0")
        self.cg_log.see("end")
        self.cg_log.configure(state="disabled")

    def _combo_log_toggle(self):
        if self.cg_log_box.winfo_manager():
            self.cg_log_box.pack_forget()
            self.cg_log_toggle.configure(text="运行日志 ▸")
            self.cg_log_last.pack(side="left", padx=(12, 8), fill="x", expand=True)
        else:
            info = {k: v for k, v in self.cg_log_pack.items() if k != "in"}
            self.cg_log_box.pack(**info, before=self.cg_log_toggle.master)
            self.cg_log_toggle.configure(text="运行日志 ▾")
            self.cg_log_last.pack_forget()
            self.cg_log.see("end")

    def _combo_log_clear(self):
        self.cg_log_last.configure(text="")
        self.cg_log.configure(state="normal")
        self.cg_log.delete("1.0", "end")
        self.cg_log.configure(state="disabled")

    # ---- 组合任务运行（和「数据下载」共用浏览器：同一时间只能跑一边）
    def _start_combo(self, only=None, auto=False):
        if self.running:
            return False
        run = list(only) if only is not None else [t for t in self.combo_tasks if t["state"] not in ("ok", "empty")]
        if not run:
            if only is None and self.combo_tasks and not auto and \
                    messagebox.askyesno("提示", "列表中的任务都已完成，是否全部重新运行？"):
                run = list(self.combo_tasks)
            else:
                if not auto:
                    messagebox.showwarning("提示", "请先在上面选好条件，点「＋ 添加任务」")
                return False
        groups = group_accounts(run, self._current_account())
        batches_acct = [(a, self._password_for(a)) for a, _ in groups]
        if any(not p for _, p in batches_acct):
            msg = "请先在「设置 › 账号」填好密码"
            if auto:
                self._combo_log("定时运行未能开始：" + msg)
            else:
                messagebox.showwarning("提示", msg)
            return False
        root_dir = os.path.abspath(self.dir_var.get().strip() or default_root())
        if not dir_usable(root_dir):
            msg = f"保存目录「{root_dir}」不可用，请到「设置 › 保存位置」重新选择"
            if auto:
                self._combo_log(msg)
            else:
                messagebox.showwarning("提示", msg)
            return False
        for k in ("gilt", "transfer", "genetic", "ebv"):
            KINDS[k][1].CONFIG["DOWNLOAD_DIR"] = self._kind_dir(root_dir, k)
        core.CONFIG["KEEP_LOGIN"] = bool(self.keep_login_var.get())
        core.CONFIG["API_MODE"] = bool(self.api_var.get())
        maps = getattr(tr.CONFIG, "maps", None)
        if maps and maps[0] is not core.CONFIG:
            maps[0]["API_MODE"] = bool(self.api_var.get())
        self._apply_folder_config()
        core.HEADLESS = bool(self.headless_var.get())
        core.STOP_EVENT = threading.Event()
        core.PROGRESS_HOOK = lambda n, total, unit="条": self.msg_q.put(("cprogress", n, total, unit))
        run = [t for _, ts in groups for t in ts]
        batches = [(acct, pwd, [(cg.ADAPTER, [self._payload(t) for t in ts])])
                   for (acct, ts), (_a, pwd) in zip(groups, batches_acct)]
        for t in run:
            t.update(state="wait", count="", elapsed="", note="", path="")
            self._combo_new_steps(t)
            for stp in t["steps"]:
                self._combo_render(t, stp)
            self._combo_render(t)
        self.combo_run, self.combo_cur, self.combo_step = run, None, None
        self.combo_done = 0
        self.cg_prog.configure(maximum=len(run), value=0)
        self.run_t0 = time.time()
        self.stop_requested = False
        self.auto_run = auto
        self.combo_running = True
        self._set_running(True)
        if self.cg_form.winfo_manager():          # 运行时收起设置，让任务列表和日志更大
            self._combo_fold()
        self.cg_stop.state(["!disabled"])
        self._combo_log(f"开始运行 {len(run)} 个组合任务（{'后台运行' if core.HEADLESS else '显示浏览器'}）")
        try:
            self.worker = threading.Thread(target=self._work_combo, args=(batches,), daemon=True)
            self.worker.start()
        except Exception as e:
            self._combo_log(f"启动失败：{type(e).__name__}: {e}")
            self._combo_finish()
            return False
        return True

    def _work_combo(self, batches):
        core.LOG_HOOK = lambda line: self.msg_q.put(("clog", re.sub(r"^\[\d{2}:\d{2}:\d{2}\]\s*", "", line)))
        cg.STEP_HOOK = lambda key, state, info: self.msg_q.put(("cstep", key, state, info))
        total = sum(len(p) for _, _, segs in batches for _, p in segs)
        n_ok = 0
        try:
            res = core.run_accounts(batches, status_fn=lambda i, n, st, info=None: self.msg_q.put(
                ("cstatus", i, st, info)))
            n_ok = len(res)
            self.msg_q.put(("cdone", n_ok, total))
        except core.StopRequested:
            self.msg_q.put(("cdone", n_ok, total))
        except (core.LoginFatal, SystemExit) as e:
            self.msg_q.put(("cerror", str(e)))
        except BaseException as e:
            self.msg_q.put(("cerror", f"{type(e).__name__}: {e}\n{traceback.format_exc()}"))
        finally:
            core.LOG_HOOK = None
            core.PROGRESS_HOOK = None
            cg.STEP_HOOK = None

    def _combo_msg(self, kind, payload):
        if kind == "clog":
            self._combo_log(payload[0])
        elif kind == "cstatus":
            i, st, info = payload
            if not 1 <= i <= len(self.combo_run):
                return
            t = self.combo_run[i - 1]
            if st == "start":
                self.combo_cur, self.combo_t0 = t, time.time()
                t.update(state="start", note="进行中…")
            else:
                t["elapsed"] = core.fmt_secs(time.time() - self.combo_t0) if self.combo_cur is t else t["elapsed"]
                t["state"] = st
                if st == "ok" and isinstance(info, dict):
                    t.update(path=info.get("path", ""), count=f"{info.get('total', '')} 头",
                             note=os.path.basename(info.get("path", "")))
                elif st in ("fail", "empty", "stopped"):
                    t["note"] = str(info or ("无数据" if st == "empty" else ""))
                for stp in t["steps"]:               # 没做到的步骤
                    if stp["state"] in ("wait", "start"):
                        stp["state"] = "skip" if st in ("fail", "empty") else ("stopped" if st == "stopped"
                                                                                else stp["state"])
                        self._combo_render(t, stp)
                if st in ("ok", "empty", "fail"):
                    self.combo_done += 1
                    self.cg_prog.configure(value=self.combo_done)
                if self.combo_cur is t:
                    self.combo_cur = None
            self._combo_render(t)
            self._combo_count()
        elif kind == "cstep":
            key, st, info = payload
            t = self.combo_cur
            if t is None:
                return
            if st == "reset":
                for stp in t["steps"]:
                    stp.update(state="wait", count="", elapsed="", note="", path="")
                    self._combo_render(t, stp)
                return
            stp = next((x for x in t["steps"] if x["key"] == key), None)
            if stp is None:
                return
            if st == "start":
                stp.update(state="start", note="进行中…", t0=time.time())
                self.combo_step = stp
            else:
                stp["state"] = st
                stp["elapsed"] = core.fmt_secs(time.time() - stp.get("t0", time.time()))
                for k in ("count", "note", "path"):
                    if info.get(k) is not None:
                        stp[k] = info[k]
                if self.combo_step is stp:
                    self.combo_step = None
            self._combo_render(t, stp)
        elif kind == "cprogress":
            n, total, unit = payload
            stp = self.combo_step
            if stp is not None and self.combo_cur is not None:
                stp["count"] = f"{n}/{total}" if total else str(n)
                stp["note"] = f"进行中：第 {n}/{total or '?'} {unit}"
                self._combo_render(self.combo_cur, stp)
        elif kind == "cdone":
            n_ok, total = payload
            stopped = self.stop_requested
            dur = core.fmt_secs(time.time() - self.run_t0)
            self._combo_finish()
            fail = sum(t["state"] == "fail" for t in self.combo_run)
            msg = ("已停止" if stopped else f"全部结束：完成 {n_ok}/{total} 个任务" + (f"，失败 {fail} 个" if fail else "")) \
                + f"，用时 {dur}"
            self._combo_log(msg)
            self.cg_status.configure(text=msg)
            if self.auto_run:
                self._after_auto_run()
        elif kind == "cerror":
            self._combo_finish()
            self._combo_log("发生错误：" + payload[0])
            self.cg_status.configure(text="出错：" + payload[0].splitlines()[0][:80])
            if self.auto_run:
                self._after_auto_run()
            else:
                messagebox.showerror("错误", payload[0].splitlines()[0])

    def _combo_finish(self):
        for t in getattr(self, "combo_run", []):
            if t["state"] in ("wait", "start"):
                t["state"] = "cancel" if t["state"] == "wait" else "stopped"
                for stp in t["steps"]:
                    if stp["state"] in ("wait", "start"):
                        stp["state"] = "cancel" if stp["state"] == "wait" else "stopped"
                        self._combo_render(t, stp)
                self._combo_render(t)
        self.combo_running = False
        self._set_running(False)
        self.cg_stop.state(["disabled"])
        self.combo_cur = self.combo_step = None
        core.STOP_EVENT = None
        self._combo_count()

    def _combo_tick(self, now):
        t, stp = self.combo_cur, self.combo_step
        if self.stop_requested:
            self.cg_status.configure(text="正在停止…")
            return
        if t is None:
            head = "正在启动浏览器并登录…" if not self.combo_done else "准备下一个任务…"
        else:
            idx = self.combo_run.index(t) + 1
            head = f"第 {idx}/{len(self.combo_run)} 个 · {t['desc'].split(' ·')[0]}" + (f" · {stp['label']}" if stp else "")
            t["elapsed"] = core.fmt_secs(now - self.combo_t0)
            self._combo_render(t)
            if stp is not None and stp.get("t0"):
                stp["elapsed"] = core.fmt_secs(now - stp["t0"])
                self._combo_render(t, stp)
        self.cg_status.configure(text=f"{head} · 已用时 {core.fmt_secs(now - self.run_t0)}")

    def _add_gilt(self):
        if self.running:
            return
        ym = self._gilt_ym()
        if not ym:
            messagebox.showwarning("提示", "请正确填写起止年月（起始不能晚于截止）")
            return
        sows = self._parse_farms(self.cg_farm.get(), LIST_TRANSFER) if self.cg_farm.get().strip() else []
        if not sows:
            messagebox.showwarning("提示", "请点「转入场」勾选场")
            return
        src = self._gilt_src_farms()
        if not src:
            messagebox.showwarning("提示", f"场列表里没有「{self.cg_src.get()}」类型的场，无法判断个体是不是从那里转来的。"
                                         "请到「设置 › 场列表」给场设置类型。")
            return
        if not (self.cg_growth.get() or self.cg_ebv.get()):
            messagebox.showwarning("提示", "「生长性能」和「育种值」至少勾选一项")
            return
        added = dup = 0
        for a, b in month_ranges(*ym, True):
            t, new = self._add_gilt_task(a, b, sows, self.cg_src.get(), self.cg_trait.get(),
                                         self.cg_growth.get(), self.cg_ebv.get(), fmt=self._gilt_fmt(),
                                         keep_raw=self.cg_raw.get())
            added += new
            dup += not new
        self._save_settings()
        self.cg_status.configure(text=f"已添加 {added} 个任务" + (f"（{dup} 个已在列表里）" if dup else "")
                                 + "，点「▶ 开始运行」")

    def _add_gilt_task(self, a, b, sows, src_type, trait, growth, ebv, account=None, fmt=None, keep_raw=True):
        src = tuple(self._gilt_src_farms(src_type))
        a = a if isinstance(a, str) else a.isoformat()
        b = b if isinstance(b, str) else b.isoformat()
        dest = self._gilt_dest(sows)
        fmt = fmt if fmt in cg.FORMATS else gilt_fmt()
        parts = "生长 + 育种值" if growth and ebv else "生长" if growth else "育种值"
        desc = f"{a[:7]} · {src_type} → {dest} · {parts}"
        return self._combo_add(dict(start=a, end=b, sow=tuple(sows), src=src, src_type=src_type, trait=trait,
                                    growth=bool(growth), ebv=bool(ebv), dest=dest, fmt=fmt,
                                    keep_raw=bool(keep_raw)), desc, account=account)

    def _ym(self):
        try:
            y1, y2 = int(self.y1.get()), int(self.y2.get())
            m1, m2 = MONTHS.index(self.m1.get()) + 1, MONTHS.index(self.m2.get()) + 1
            if not (2000 <= y1 <= 2100 and 2000 <= y2 <= 2100):
                return None
            return y1, m1, y2, m2
        except (ValueError, tk.TclError):
            return None

    def _set_ym(self, y1, m1, y2, m2):
        self.y1.set(str(y1))
        self.m1.set(f"{m1}月")
        self.y2.set(str(y2))
        self.m2.set(f"{m2}月")

    def _update_t_quarters(self):
        """猪只转移的季度按钮：和母猪综合查询一样，还没到或还没过完的季度不能点。"""
        today = clock.today()
        try:
            y = int(self.y1.get())
        except (ValueError, tk.TclError):
            y = None
        for q, b in getattr(self, "tq_btns", {}).items():
            ok = y is not None and 2000 <= y <= 2100 and today > month_last_day(y, q * 3)
            b.state(["!disabled"] if ok and not self.running else ["disabled"])

    def _show_range(self):
        self._update_t_quarters()
        ym = self._ym()
        if not ym:
            self.range_lbl.configure(text="年份格式不正确")
        elif (ym[0], ym[1]) > (ym[2], ym[3]):
            self.range_lbl.configure(text="起始年月不能晚于截止年月")
        else:
            self.range_lbl.configure(text=f"即 {datetime.date(ym[0], ym[1], 1)} 至 {month_last_day(ym[2], ym[3])}")

    def _t_this_month(self):
        t = clock.today()
        self._set_ym(t.year, t.month, t.year, t.month)

    def _t_last_month(self):
        d = clock.today().replace(day=1) - datetime.timedelta(days=1)
        self._set_ym(d.year, d.month, d.year, d.month)

    def _t_3m(self):
        t = clock.today()
        y, m = t.year, t.month - 2
        if m < 1:
            y, m = y - 1, m + 12
        self._set_ym(y, m, t.year, t.month)

    def _t_ytd(self):
        t = clock.today()
        self._set_ym(t.year, 1, t.year, t.month)

    def _t_last_year(self):
        y = clock.today().year - 1
        self._set_ym(y, 1, y, 12)

    def _t_quarter(self, q):
        try:
            y = int(self.y1.get())
        except ValueError:
            return
        if clock.today() <= month_last_day(y, q * 3):
            return
        self._set_ym(y, q * 3 - 2, y, q * 3)

    def _add_transfer(self):
        if self.running:
            return
        ym = self._ym()
        if not ym:
            messagebox.showwarning("提示", "请正确填写起始、截止年月")
            return
        y1, m1, y2, m2 = ym
        if (y1, m1) > (y2, m2):
            messagebox.showwarning("提示", "起始年月不能晚于截止年月")
            return
        farms = self._parse_farms(self.t_farm.get(), LIST_TRANSFER)
        if not farms:
            messagebox.showwarning("提示", "请点「查询场」勾选场（场列表在「设置 › 场列表」里编辑）")
            return
        out, inn = self._io_values()
        if out and inn and (out == inn or any(tr.resolve_inout(fm, out) == tr.resolve_inout(fm, inn)
                                              for fm in farms)):
            messagebox.showwarning("提示", "转出场和转入场不能是同一个场")
            return
        if out and inn and not any(fm in (tr.resolve_inout(fm, out), tr.resolve_inout(fm, inn)) for fm in farms):
            if not messagebox.askyesno("确认", "转出场和转入场都不是查询场：平台只会查到查询场的单据，"
                                              "可能查不到数据。仍然添加吗？"):
                return
        ranges = month_ranges(y1, m1, y2, m2, bool(self.split_var.get()))
        total = len(farms) * len(ranges)
        if total > 60 and not messagebox.askyesno("确认", f"将生成 {total} 个任务，确定添加吗？"):
            return
        force = bool(self.t_force.get())
        self._apply_refresh_months()
        added = dup = skipped = 0
        for fm in farms:
            for a, b in ranges:
                r = self._add_transfer_task(fm, a, b, force, out=out, inn=inn)
                if r == "skip":
                    skipped += 1
                elif r:
                    added += 1
                else:
                    dup += 1
        self._remember_farms(LIST_TRANSFER, farms)
        self._after_add(added, dup)
        if skipped:
            self.status_var.set(self.status_var.get() + f"（{skipped} 个整月以前已下完，已跳过）")
        if force:
            self.t_force.set(False)

    def _add_transfer_task(self, fm, a, b, force=False, account=None, out="", inn=""):
        """添加一个猪只转移任务。返回 True / False（已在列表）/ "skip"（以前已完整下完的整月）。
        out / inn：转出场、转入场（"" = 不限；「（查询场）」= 就是 fm）。"""
        out, inn = tr.resolve_inout(fm, out), tr.resolve_inout(fm, inn)
        tag = tr.inout_tag(fm, out, inn)
        io = {k: v for k, v in (("out", out), ("inn", inn)) if v}   # 不限时不放进任务参数（和旧任务一致）
        t, new = self._add("transfer", f"{fm}{' · ' + tag if tag else ''}  {a} ~ {b}",
                           account=account or self._acct_for("transfer", LIST_TRANSFER, fm),
                           farm=fm, start=a.isoformat(), end=b.isoformat(), **io)
        if not new and not (force and t["state"] == "skip"):
            return False
        info = None
        if not force:
            tr.CONFIG["DOWNLOAD_DIR"] = self._kind_dir(self.dir_var.get().strip() or default_root(), "transfer")
            self._apply_folder_config()
            info = tr.skip_info(tr.make_group(fm, a.isoformat(), b.isoformat(), out, inn))
        if info:
            path, n = info
            t.update(state="skip", path=path, n=None, count="" if n is None else f"{n:,}",
                     note="以前已完整下完；勾选「强制重新检查」可重新搜索")
            self._render(t)
            return "skip"
        if t["state"] == "skip":
            t.update(state="wait", path="", count="", note="")
            self._render(t)
        return True

    # ---------------------------------------------------------------- 母猪档案
    def _tab_sow(self, nb):
        f = ttk.Frame(nb, padding=(6, 14, 6, 2))
        nb.add(f, text=sw.TITLE)
        f.columnconfigure(2, weight=1)
        saved_stages = self.settings.get("sow_stages") or sw.STAGE_NAMES
        saved_farms = self.settings.get("sow_stage_farms") or {}
        self.stage_vars, self.stage_farm_vars, self.stage_boxes, self.stage_infos = {}, {}, {}, {}
        for r, name in enumerate(sw.STAGE_NAMES):
            v = tk.BooleanVar(value=name in saved_stages)
            self.stage_vars[name] = v
            ttk.Checkbutton(f, text=name, variable=v, width=18).grid(row=r, column=0, sticky="w", pady=3)
            ttk.Label(f, text="所在场").grid(row=r, column=1, sticky="w", padx=(10, 8))
            fv = tk.StringVar(value=saved_farms.get(name, ALL_FARMS))
            self.stage_farm_vars[name] = fv
            box = ttk.Combobox(f, textvariable=fv, width=40)
            box.grid(row=r, column=2, sticky="ew", pady=3)
            self.stage_boxes[name] = box
            self._make_picker(box, fv, name)
            b = ttk.Button(f, text="场列表设置 ›", style="Link.TButton", command=self._goto_farm_settings)
            b.grid(row=r, column=3, sticky="w", padx=(8, 0))
            info = ttk.Label(f, text="", style="Hint.TLabel", width=12)
            info.grid(row=r, column=4, sticky="w", padx=(8, 0))
            self.stage_infos[name] = info
            self.lock_widgets.append(b)
        n = len(sw.STAGE_NAMES)
        ttk.Label(f, text="点选择框勾选场（场列表各页签共用，按类型分组）；每个勾选的场各下载一次",
                  style="Hint.TLabel").grid(row=n, column=0, columnspan=5, sticky="w", pady=(2, 0))
        row = ttk.Frame(f)
        row.grid(row=n + 1, column=0, columnspan=5, sticky="ew", pady=(6, 0))
        ttk.Label(row, text="下载后自动在表格里追加「场」「阶段类型」列，并记录到「母猪档案下载记录.csv」",
                  style="Hint.TLabel").pack(side="left")
        b = ttk.Button(row, text="＋ 添加到任务列表", style="Accent.TButton", command=self._add_sow)
        b.pack(side="right")
        self._after_check(row, "sow")
        self.lock_widgets.append(b)
        self._refresh_farm_boxes()

    def _add_sow(self):
        if self.running:
            return
        stages = [s for s in sw.STAGE_NAMES if self.stage_vars[s].get()]
        if not stages:
            messagebox.showwarning("提示", "请至少勾选一个阶段")
            return
        plan = []
        for st in stages:
            farms = self._parse_farms(self.stage_farm_vars[st].get(), st)
            if not farms:
                messagebox.showwarning("提示", f"「{st}」没有勾选场：请点这一行的「所在场」勾选（场列表在「设置 › 场列表」里编辑）")
                return
            plan += [(fm, st) for fm in farms]
            self._remember_farms(st, farms)
        added = sum(1 for fm, st in plan if self._add("sow", f"{fm} · {st}", account=self._acct_for("sow", st, fm),
                                                       farm=fm, stage=st)[1])
        self._after_add(added, len(plan) - added)

    # ---------------------------------------------------------------- 遗传性状查询
    def _tab_genetic(self, nb):
        last = self.settings.get("genetic_last") or {}
        f = ttk.Frame(nb, padding=(6, 14, 6, 2))
        nb.add(f, text=gn.TITLE)
        f.columnconfigure(1, weight=1)
        f.columnconfigure(3, weight=1)
        lp = {"sticky": "w", "padx": (0, 10), "pady": 3}

        ttk.Label(f, text="性状").grid(row=0, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=0, column=1, sticky="w")
        traits = list(gn.TRAITS)
        self.g_trait = tk.StringVar(value=last.get("trait") if last.get("trait") in traits else traits[0])
        ttk.Combobox(row, textvariable=self.g_trait, values=traits, state="readonly", width=12).pack(side="left")
        ttk.Label(row, text="基因组选种 › 性状信息 › 遗传性状查询", style="Hint.TLabel").pack(side="left", padx=(10, 0))

        ttk.Label(f, text="测定猪场").grid(row=1, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=1, column=1, sticky="ew")
        row.columnconfigure(0, weight=1)
        self.g_farm = tk.StringVar(value=last.get("farm") or G_ANY)
        self.g_farm_cb = ttk.Combobox(row, textvariable=self.g_farm, height=25)
        self.g_farm_cb.grid(row=0, column=0, sticky="ew")
        self._make_picker(self.g_farm_cb, self.g_farm, LIST_GENETIC, any_label=G_ANY)
        b = ttk.Button(row, text="场列表设置 ›", style="Link.TButton", command=self._goto_farm_settings)
        b.grid(row=0, column=1, padx=(8, 0))
        self.g_info = ttk.Label(row, text="", style="Hint.TLabel", width=10)
        self.g_info.grid(row=0, column=2, padx=(8, 0))
        self.lock_widgets.append(b)

        ttk.Label(f, text="结测日期").grid(row=2, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=2, column=1, sticky="w")
        self.g_mode = tk.StringVar(value="range" if last.get("mode") == "range" else "none")
        ttk.Radiobutton(row, text="不限", value="none", variable=self.g_mode,
                        command=self._g_mode_changed).pack(side="left")
        ttk.Radiobutton(row, text="指定", value="range", variable=self.g_mode,
                        command=self._g_mode_changed).pack(side="left", padx=(12, 8))
        self.g_start = tk.StringVar(value=last.get("start", ""))
        self.g_end = tk.StringVar(value=last.get("end", ""))
        self.g_e1 = ttk.Entry(row, textvariable=self.g_start, width=12, justify="center")
        self.g_e1.pack(side="left")
        ttk.Label(row, text="至").pack(side="left", padx=6)
        self.g_e2 = ttk.Entry(row, textvariable=self.g_end, width=12, justify="center")
        self.g_e2.pack(side="left")
        self.g_split = tk.BooleanVar(value=bool(last.get("split", True)))
        ttk.Checkbutton(row, text="按月拆分", variable=self.g_split).pack(side="left", padx=(12, 0))

        ttk.Label(f, text="快捷").grid(row=3, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=3, column=1, sticky="w")
        for txt, fn in [("本月", self._g_month), ("上月", self._g_last_month), ("近3个月", self._g_3m),
                        ("本年至今", self._g_ytd), ("去年", self._g_last_year)]:
            ttk.Button(row, text=txt, style="Chip.TButton", command=fn).pack(side="left", padx=(0, 6))

        ttk.Label(f, text="国标编码").grid(row=0, column=2, sticky="nw", padx=(24, 10), pady=3)
        box = tk.Frame(f, bg=C["card"], highlightthickness=1, highlightbackground=C["line"],
                       highlightcolor=C["accent"])
        box.grid(row=1, column=3, rowspan=3, sticky="nsew", pady=3)
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        self.g_text = tk.Text(box, height=4, width=30, font=self.F(9), relief="flat", borderwidth=0,
                              highlightthickness=0, padx=6, pady=4, wrap="none", undo=True,
                              selectbackground=C["select"], background=C["field"], foreground=C["text"])
        self.g_text.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(box, orient="vertical", command=self.g_text.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.g_text.configure(yscrollcommand=sb.set)
        self.g_text.bind("<<Modified>>", self._g_codes_changed)
        row = ttk.Frame(f)
        row.grid(row=0, column=3, sticky="ew")
        self.g_count = ttk.Label(row, text="", style="Hint.TLabel")
        self.g_count.pack(side="left")
        b1 = ttk.Button(row, text="清空", style="Chip.TButton", command=lambda: self.g_text.delete("1.0", "end"))
        b1.pack(side="right")
        b2 = ttk.Button(row, text="从文件导入…", style="Chip.TButton", command=self._g_import)
        b2.pack(side="right", padx=(0, 6))
        self.lock_widgets += [b1, b2]

        row = ttk.Frame(f)
        row.grid(row=4, column=0, columnspan=4, sticky="ew", pady=(6, 0))
        ttk.Label(row, text="三项都可留空（= 不限）；测定猪场点开勾选；编码每行一个，超 400 个自动分批再合并；超 5 万条按结测日期拆分",
                  style="Hint.TLabel").pack(side="left")
        b = ttk.Button(row, text="＋ 添加到任务列表", style="Accent.TButton", command=self._add_genetic)
        b.pack(side="right")
        self._after_check(row, "genetic")
        self.lock_widgets.append(b)
        self._g_mode_changed()
        self._g_codes_changed()
        self._refresh_farm_boxes()

    def _g_mode_changed(self):
        st = ["!disabled"] if self.g_mode.get() == "range" and not self.running else ["disabled"]
        for e in (self.g_e1, self.g_e2):
            e.state(st)

    def _g_set(self, s, e):
        self.g_mode.set("range")
        self._g_mode_changed()
        self.g_start.set(s.isoformat())
        self.g_end.set(e.isoformat())

    def _g_month(self):
        t = clock.today()
        self._g_set(t.replace(day=1), t)

    def _g_last_month(self):
        end = clock.today().replace(day=1) - datetime.timedelta(days=1)
        self._g_set(end.replace(day=1), end)

    def _g_3m(self):
        t = clock.today()
        y, m = t.year, t.month - 2
        if m < 1:
            y, m = y - 1, m + 12
        self._g_set(datetime.date(y, m, 1), t)

    def _g_ytd(self):
        t = clock.today()
        self._g_set(datetime.date(t.year, 1, 1), t)

    def _g_last_year(self):
        y = clock.today().year - 1
        self._g_set(datetime.date(y, 1, 1), datetime.date(y, 12, 31))

    def _g_codes(self):
        return gn.parse_codes(self.g_text.get("1.0", "end"))

    def _g_codes_changed(self, _e=None):
        try:
            self.g_text.edit_modified(False)
        except tk.TclError:
            pass
        codes, bad = self._g_codes()
        n, size = len(codes), gn.CONFIG["CODE_BATCH"]
        if not n:
            txt = "不填 = 不限；可粘贴，每行一个"
        else:
            txt = f"共 {n} 个" + (f"，分 {-(-n // size)} 批导出后合并" if n > size else "")
        if bad:
            txt += f"；{len(bad)} 处不像编码，已忽略（如 {bad[0][:16]}）"
        self.g_count.configure(text=txt)

    def _g_import(self):
        if self.running:
            return
        p = filedialog.askopenfilename(parent=self.root, title="选择国标编码文件",
                                       filetypes=[("编码文件", "*.txt *.csv *.xlsx *.xls"), ("所有文件", "*.*")])
        if not p:
            return
        try:
            codes = gn.codes_from_file(p)
        except Exception as e:
            messagebox.showerror("导入失败", f"无法读取「{os.path.basename(p)}」：{e}")
            return
        if not codes:
            messagebox.showwarning("提示", "文件里没有找到国标编码（Excel 请把编码放在表头含「国标」的一列）")
            return
        old, _bad = self._g_codes()
        merged = old + [c for c in codes if c.upper() not in {x.upper() for x in old}]
        self.g_text.delete("1.0", "end")
        self.g_text.insert("1.0", "\n".join(merged))
        self._g_codes_changed()
        self.status_var.set(f"已从「{os.path.basename(p)}」导入 {len(codes)} 个国标编码（去重后共 {len(merged)} 个）")

    def _g_farms(self):
        text = self.g_farm.get().strip()
        if not text or text in (G_ANY, "不限", "全部场", gn.ALL_FARM_TEXT):
            return [""]
        return self._parse_farms(text, LIST_GENETIC)

    def _add_genetic(self):
        if self.running:
            return
        trait = self.g_trait.get()
        farms = self._g_farms()
        if not farms:
            messagebox.showwarning("提示", "场列表为空：请到「设置 › 场列表」添加场，或选「不限」")
            return
        codes, bad = self._g_codes()
        if self.g_mode.get() == "range":
            s, e = _valid_date(self.g_start.get()), _valid_date(self.g_end.get())
            if s is None or e is None:
                messagebox.showwarning("提示", "结测日期格式应为 YYYY-MM-DD，例如 2026-08-01；不限日期请选「不限」")
                return
            if s > e:
                messagebox.showwarning("提示", "开始日期不能晚于结束日期")
                return
            ranges = [(a.isoformat(), b.isoformat())
                      for a, b in (sp.split_months(s, e) if self.g_split.get() else [(s, e)])]
        else:
            ranges = [("", "")]
        if bad and not messagebox.askyesno("确认", f"国标编码里有 {len(bad)} 处不像编码（如「{bad[0][:20]}」），"
                                                     f"将忽略这些内容，只用 {len(codes)} 个编码。继续吗？"):
            return
        if farms == [""] and ranges == [("", "")] and not codes:
            if not messagebox.askyesno("确认", f"测定猪场、结测日期、国标编码都没有填：将导出全部{trait}数据。\n"
                                                "数据量很大（超过 5 万条会自动按结测日期分段，耗时较长），确定吗？"):
                return
        total = len(farms) * len(ranges)
        if total > 60 and not messagebox.askyesno("确认", f"将生成 {total} 个任务，确定添加吗？"):
            return
        added = dup = 0
        for fm in farms:
            for a, b in ranges:
                t = gn.make_task(fm, a, b, codes, trait)
                if self._add("genetic", gn.task_name(t), account=self._acct_for("genetic", LIST_GENETIC, fm),
                             trait=trait, farm=fm, start=a, end=b, codes=tuple(codes))[1]:
                    added += 1
                else:
                    dup += 1
        self._remember_farms(LIST_GENETIC, [x for x in farms if x])
        self._after_add(added, dup)

    # ---------------------------------------------------------------- 育种值查询
    def _tab_ebv(self, nb):
        f = ttk.Frame(nb, padding=(6, 14, 6, 2))
        nb.add(f, text=ev.TITLE)
        f.columnconfigure(1, weight=1)
        f.rowconfigure(1, weight=1)
        lp = {"sticky": "nw", "padx": (0, 10), "pady": 3}
        ttk.Label(f, text="国标编码").grid(row=0, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=0, column=1, sticky="ew")
        ttk.Label(row, text="基因组选种 › 育种值 › 育种值查询 › 按个体", style="Hint.TLabel").pack(side="left")
        self.e_count = ttk.Label(row, text="", style="Hint.TLabel")
        self.e_count.pack(side="left", padx=(16, 0))
        b1 = ttk.Button(row, text="清空", style="Chip.TButton", command=lambda: self.e_text.delete("1.0", "end"))
        b1.pack(side="right")
        b2 = ttk.Button(row, text="从文件导入…", style="Chip.TButton", command=self._e_import)
        b2.pack(side="right", padx=(0, 6))
        b3 = ttk.Button(row, text="复制「遗传性状」里的编码", style="Chip.TButton", command=self._e_copy_genetic)
        b3.pack(side="right", padx=(0, 6))
        self.lock_widgets += [b1, b2, b3]
        box = tk.Frame(f, bg=C["card"], highlightthickness=1, highlightbackground=C["line"],
                       highlightcolor=C["accent"])
        box.grid(row=1, column=1, sticky="nsew", pady=3)
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        self.e_text = tk.Text(box, height=5, width=30, font=self.F(9), relief="flat", borderwidth=0,
                              highlightthickness=0, padx=6, pady=4, wrap="none", undo=True,
                              selectbackground=C["select"], background=C["field"], foreground=C["text"])
        self.e_text.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(box, orient="vertical", command=self.e_text.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.e_text.configure(yscrollcommand=sb.set)
        self.e_text.bind("<<Modified>>", self._e_codes_changed)
        row = ttk.Frame(f)
        row.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        ttk.Label(row, text="只按国标编码查询（必填），每行一个；超过 400 个自动分批导出再合并成一个文件；不涉及日期",
                  style="Hint.TLabel").pack(side="left")
        b = ttk.Button(row, text="＋ 添加到任务列表", style="Accent.TButton", command=self._add_ebv)
        b.pack(side="right")
        self._after_check(row, "ebv")
        self.lock_widgets.append(b)
        self._e_codes_changed()

    def _e_codes(self):
        return gn.parse_codes(self.e_text.get("1.0", "end"))

    def _e_codes_changed(self, _e=None):
        try:
            self.e_text.edit_modified(False)
        except tk.TclError:
            pass
        codes, bad = self._e_codes()
        n, size = len(codes), ev.CONFIG["CODE_BATCH"]
        if not n:
            txt = "必填：粘贴国标编码，每行一个"
        else:
            txt = f"共 {n} 个" + (f"，分 {-(-n // size)} 批导出后合并" if n > size else "")
        if bad:
            txt += f"；{len(bad)} 处不像编码，已忽略（如 {bad[0][:16]}）"
        self.e_count.configure(text=txt)

    def _e_set_codes(self, codes, src):
        old, _bad = self._e_codes()
        seen = {x.upper() for x in old}
        merged = old + [c for c in codes if c.upper() not in seen]
        self.e_text.delete("1.0", "end")
        self.e_text.insert("1.0", "\n".join(merged))
        self._e_codes_changed()
        self.status_var.set(f"已从{src}导入 {len(codes)} 个国标编码（去重后共 {len(merged)} 个）")

    def _e_import(self):
        if self.running:
            return
        p = filedialog.askopenfilename(parent=self.root, title="选择国标编码文件",
                                       filetypes=[("编码文件", "*.txt *.csv *.xlsx *.xls"), ("所有文件", "*.*")])
        if not p:
            return
        try:
            codes = gn.codes_from_file(p)
        except Exception as e:
            messagebox.showerror("导入失败", f"无法读取「{os.path.basename(p)}」：{e}")
            return
        if not codes:
            messagebox.showwarning("提示", "文件里没有找到国标编码（Excel 请把编码放在表头含「国标」的一列）")
            return
        self._e_set_codes(codes, f"「{os.path.basename(p)}」")

    def _e_copy_genetic(self):
        if self.running:
            return
        codes, _bad = self._g_codes()
        if not codes:
            messagebox.showwarning("提示", "「遗传性状查询」页里还没有填国标编码")
            return
        self._e_set_codes(codes, "「遗传性状查询」页")

    def _add_ebv(self):
        if self.running:
            return
        codes, bad = self._e_codes()
        if not codes:
            messagebox.showwarning("提示", "育种值查询必须填国标编码：请粘贴（每行一个）或从文件导入")
            return
        if bad and not messagebox.askyesno("确认", f"国标编码里有 {len(bad)} 处不像编码（如「{bad[0][:20]}」），"
                                                     f"将忽略这些内容，只用 {len(codes)} 个编码。继续吗？"):
            return
        t = ev.make_task(codes)
        added = self._add("ebv", ev.task_name(t), account=self._acct_for("ebv", "", ""), codes=tuple(codes))[1]
        self._after_add(int(added), int(not added))

    # ---------------------------------------------------------------- 系谱查询
    def _tab_pedigree(self, nb):
        last = self.settings.get("pedigree_last") or {}
        f = ttk.Frame(nb, padding=(6, 14, 6, 2))
        nb.add(f, text=pd.TITLE)
        f.columnconfigure(1, weight=1)
        f.rowconfigure(1, weight=1)
        lp = {"sticky": "w", "padx": (0, 10), "pady": 3}

        ttk.Label(f, text="国标编码").grid(row=0, column=0, sticky="nw", padx=(0, 10), pady=3)
        row = ttk.Frame(f)
        row.grid(row=0, column=1, sticky="ew")
        ttk.Label(row, text="基因组选种 › 基础信息 › 系谱信息", style="Hint.TLabel").pack(side="left")
        self.p_count = ttk.Label(row, text="", style="Hint.TLabel")
        self.p_count.pack(side="left", padx=(16, 0))
        b1 = ttk.Button(row, text="清空", style="Chip.TButton", command=lambda: self.p_text.delete("1.0", "end"))
        b1.pack(side="right")
        b2 = ttk.Button(row, text="从文件导入…", style="Chip.TButton", command=self._p_import)
        b2.pack(side="right", padx=(0, 6))
        b3 = ttk.Button(row, text="复制「育种值」里的编码", style="Chip.TButton",
                        command=lambda: self._p_copy_from(self._e_codes, "育种值查询"))
        b3.pack(side="right", padx=(0, 6))
        self.lock_widgets += [b1, b2, b3]
        box = tk.Frame(f, bg=C["card"], highlightthickness=1, highlightbackground=C["line"],
                       highlightcolor=C["accent"])
        box.grid(row=1, column=1, sticky="nsew", pady=3)
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        self.p_text = tk.Text(box, height=4, width=30, font=self.F(9), relief="flat", borderwidth=0,
                              highlightthickness=0, padx=6, pady=4, wrap="none", undo=True,
                              selectbackground=C["select"], background=C["field"], foreground=C["text"])
        self.p_text.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(box, orient="vertical", command=self.p_text.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.p_text.configure(yscrollcommand=sb.set)
        self.p_text.bind("<<Modified>>", self._p_codes_changed)

        ttk.Label(f, text="场").grid(row=2, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=2, column=1, sticky="ew")
        row.columnconfigure(0, weight=1)
        self.p_farm = tk.StringVar(value=last.get("farm") or ALL_FARMS)
        self.p_farm_cb = ttk.Combobox(row, textvariable=self.p_farm, height=25)
        self.p_farm_cb.grid(row=0, column=0, sticky="ew")
        self._make_picker(self.p_farm_cb, self.p_farm, LIST_PEDIGREE)
        b = ttk.Button(row, text="场列表设置 ›", style="Link.TButton", command=self._goto_farm_settings)
        b.grid(row=0, column=1, padx=(8, 0))
        self.p_info = ttk.Label(row, text="", style="Hint.TLabel", width=10)
        self.p_info.grid(row=0, column=2, padx=(8, 0))
        self.lock_widgets.append(b)

        ttk.Label(f, text="在场状态").grid(row=3, column=0, **lp)
        row = ttk.Frame(f)
        row.grid(row=3, column=1, sticky="w")
        st = last.get("status") if last.get("status") in pd.STATUS_ORDER else pd.STATUS_DEFAULT
        self.p_status = tk.StringVar(value=st)
        ttk.Combobox(row, textvariable=self.p_status, values=list(pd.STATUS_ORDER), state="readonly",
                     width=18).pack(side="left")
        ttk.Label(row, text="先按「在场」把场列表逐个查一遍，没找到的再按「离场」逐个查；查到的编码不再重复查",
                  style="Hint.TLabel").pack(side="left", padx=(10, 0))

        row = ttk.Frame(f)
        row.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        ttk.Label(row, text="编码自动去重；每次最多 400 个，超出自动分批；每次查询的文件按「场_状态_批次」命名保留，最后合并成一个完整文件",
                  style="Hint.TLabel").pack(side="left")
        b = ttk.Button(row, text="＋ 添加到任务列表", style="Accent.TButton", command=self._add_pedigree)
        b.pack(side="right")
        self._after_check(row, "pedigree")
        self.lock_widgets.append(b)
        self._p_codes_changed()
        self._refresh_farm_boxes()

    def _p_codes(self):
        return gn.parse_codes(self.p_text.get("1.0", "end"))

    def _p_codes_changed(self, _e=None):
        try:
            self.p_text.edit_modified(False)
        except tk.TclError:
            pass
        raw = [x for x in re.split(r"[\s,，;；、|]+", self.p_text.get("1.0", "end")) if x.strip()]
        codes, bad = self._p_codes()
        dup = len(raw) - len(codes) - len(bad)
        if not codes:
            txt = "必填：粘贴国标编码，每行一个"
        else:
            txt = f"共 {len(codes)} 个" + (f"（已去掉重复 {dup} 个）" if dup > 0 else "") \
                + ("，每次 400 个分批查" if len(codes) > ev.CONFIG["CODE_BATCH"] else "")
        if bad:
            txt += f"；{len(bad)} 处不像编码，已忽略（如 {bad[0][:16]}）"
        self.p_count.configure(text=txt)

    def _p_set_codes(self, codes, src):
        old, _bad = self._p_codes()
        seen = {x.upper() for x in old}
        merged = old + [c for c in codes if c.upper() not in seen]
        self.p_text.delete("1.0", "end")
        self.p_text.insert("1.0", "\n".join(merged))
        self._p_codes_changed()
        self.status_var.set(f"已从{src}导入 {len(codes)} 个国标编码（去重后共 {len(merged)} 个）")

    def _p_import(self):
        if self.running:
            return
        p = filedialog.askopenfilename(parent=self.root, title="选择国标编码文件",
                                       filetypes=[("编码文件", "*.txt *.csv *.xlsx *.xls"), ("所有文件", "*.*")])
        if not p:
            return
        try:
            codes = gn.codes_from_file(p)
        except Exception as e:
            messagebox.showerror("导入失败", f"无法读取「{os.path.basename(p)}」：{e}")
            return
        if not codes:
            messagebox.showwarning("提示", "文件里没有找到国标编码（Excel 请把编码放在表头含「国标」的一列）")
            return
        self._p_set_codes(codes, f"「{os.path.basename(p)}」")

    def _p_copy_from(self, getter, name):
        if self.running:
            return
        codes, _bad = getter()
        if not codes:
            messagebox.showwarning("提示", f"「{name}」页里还没有填国标编码")
            return
        self._p_set_codes(codes, f"「{name}」页")

    def _add_pedigree(self):
        if self.running:
            return
        codes, bad = self._p_codes()
        if not codes:
            messagebox.showwarning("提示", "系谱查询必须填国标编码：请粘贴（每行一个）或从文件导入")
            return
        farms = self._parse_farms(self.p_farm.get(), LIST_PEDIGREE)
        if not farms:
            messagebox.showwarning("提示", "请点「场」勾选要查询的场；场列表在「设置 › 场列表」里编辑")
            return
        if bad and not messagebox.askyesno("确认", f"国标编码里有 {len(bad)} 处不像编码（如「{bad[0][:20]}」），"
                                                     f"将忽略这些内容，只用 {len(codes)} 个编码。继续吗？"):
            return
        status = self.p_status.get() if self.p_status.get() in pd.STATUS_ORDER else pd.STATUS_DEFAULT
        # 选的场分属不同账号时拆开：每个账号一个任务，只查它自己的场
        by_acct = {}
        for fm in farms:
            by_acct.setdefault(self._acct_for("pedigree", LIST_PEDIGREE, fm), []).append(fm)
        added = dup = 0
        for acct, fms in by_acct.items():
            t = pd.make_task(codes, fms, status)
            new = self._add("pedigree", pd.task_name(t), account=acct, codes=tuple(t["codes"]),
                            farms=tuple(t["farms"]), status=status)[1]
            added, dup = added + int(new), dup + int(not new)
        self._remember_farms(LIST_PEDIGREE, farms)
        self._after_add(added, dup)

    # ---------------------------------------------------------------- 场列表
    def _choices(self, key):
        lst = self.lists[key]
        return ([ALL_FARMS] + lst) if len(lst) > 1 else list(lst)

    def _refresh_farm_boxes(self):
        self.r_org_cb.configure(values=self._choices(LIST_REPORT))
        self.r_info.configure(text=f"共 {len(self.lists[LIST_REPORT])} 个")
        total = len(self.farms)
        self._refresh_farm_card()

        def info(var, key, any_label=None):
            if not total:
                return "场列表为空"
            cur = var.get().strip()
            if any_label and cur in ("", any_label):
                return f"共 {total} 个场"
            n = total if cur == ALL_FARMS else len(self._parse_farms(cur, key))
            return f"已选 {n} / {total}"
        self.t_info.configure(text=info(self.t_farm, LIST_TRANSFER))
        for st in sw.STAGE_NAMES:
            self.stage_infos[st].configure(text=info(self.stage_farm_vars[st], st))
        if hasattr(self, "g_farm_cb"):
            self.g_info.configure(text=info(self.g_farm, LIST_GENETIC, G_ANY))
        if hasattr(self, "p_farm_cb"):
            self.p_info.configure(text=info(self.p_farm, LIST_PEDIGREE))

    def _parse_farms(self, text, key):
        text = (text or "").strip()
        lst = self.lists[key]
        if not text or text == ALL_FARMS:
            return list(lst) if text == ALL_FARMS or key not in (LIST_TRANSFER, LIST_REPORT) else []
        out = []
        for n in split_names(text):
            if n == ALL_FARMS:
                out += [x for x in lst if x not in out]
            elif n not in out and n != "当前场":
                out.append(n)
        return out

    def _remember_farms(self, key, farms):
        """新输入的场自动加入场列表（猪只转移 / 母猪档案 / 遗传性状 / 系谱共用一份）。"""
        new = [f for f in farms if f not in self.lists[key] and f not in (ALL_FARMS, G_ANY)]
        if new:
            if key in self.farm_keys:
                self.farms += [{"name": f, "types": [self.farm_types[0] if self.farm_types else DEFAULT_FARM_TYPES[0]],
                                "account": ""} for f in new]
                self._sync_farm_lists()
            else:
                self.lists[key] += new
            self._refresh_farm_boxes()
        self._save_settings()

    def _sync_farm_lists(self):
        """共用场列表 → 各功能的场列表和「场 → 账号」（其他代码照旧按功能取）。"""
        names = [f["name"] for f in self.farms]
        acct = {f["name"]: f["account"] for f in self.farms if f.get("account")}
        for k in self.farm_keys:
            self.lists[k] = list(names)
            self.farm_acct[k] = dict(acct)
        used = [t for f in self.farms for t in f["types"]]
        self.farm_types = list(dict.fromkeys([*self.farm_types, *used]))

    def _farm_groups(self, names=None):
        """按类型分组：[(类型, [场名, ...]), ...]，类型顺序按 farm_types。"""
        names = set(names) if names is not None else None
        groups = {t: [] for t in self.farm_types}
        for f in self.farms:
            if names is None or f["name"] in names:
                for t in f["types"] or [NO_TYPE]:                  # 一个场有几个类型，就出现在几组里
                    groups.setdefault(t, []).append(f["name"])
        return [(t, ns) for t, ns in groups.items() if ns]

    # ---------------------------------------------------------------- 勾选选场
    def _make_picker(self, cb, var, key, any_label=None):
        """把场的下拉框变成「点开勾选」：点一下弹出按类型分组的勾选面板。var 里存勾选的场（、隔开），
        全选时存「（场列表中全部场）」；any_label（如遗传性状的「不限」）表示不限定场。"""
        cb.configure(state="readonly", values=[])
        old = getattr(self, "_old_lists", {}).get(key)
        if old and var.get().strip() == ALL_FARMS and set(old) != {f["name"] for f in self.farms}:
            var.set("、".join(old))

        def open_(_e=None):
            if cb.instate(["disabled"]):
                return "break"
            self._farm_popup(cb, var, key, any_label)
            return "break"
        var.trace_add("write", lambda *a: self.root.after_idle(self._refresh_farm_boxes))
        cb.bind("<Button-1>", open_)
        cb.bind("<Down>", open_)
        cb.bind("<Return>", open_)

    def _farm_popup(self, anchor, var, key, any_label=None):
        cur = var.get().strip()
        if cur == ALL_FARMS:
            chosen = set(self.lists[key])
        elif any_label and cur in ("", any_label):
            chosen = set()
        else:
            chosen = set(split_names(cur))
        pop = tk.Toplevel(self.root)
        pop.overrideredirect(True)
        pop.configure(bg=C["border"])
        inner = ttk.Frame(pop, padding=(14, 10))
        inner.pack(padx=1, pady=1, fill="both", expand=True)
        vars_, group_vars = {}, []
        cols = 4
        row = 0
        any_var = None
        if any_label:
            any_var = tk.BooleanVar(value=not chosen)
            ttk.Checkbutton(inner, text=any_label, variable=any_var).grid(row=row, column=0, columnspan=cols,
                                                                         sticky="w")
            row += 1
        def refresh(*_):
            n = sum(v.get() for v in vars_.values())
            for gv, names, lab in group_vars:
                k = sum(vars_[x].get() for x in names)
                gv.set(k == len(names))
                lab.configure(text=f"已选 {k} / {len(names)}")
            if any_var is not None and n:
                any_var.set(False)
            summary.configure(text=f"共勾选 {n} 个场：每个场一个任务" if n else
                              (f"未勾选：{any_label}" if any_label else "还没有勾选场"))
        groups = self._farm_groups()
        if not groups:
            ttk.Label(inner, text="场列表是空的：点「编辑场列表…」添加场", style="Hint.TLabel").grid(
                row=row, column=0, columnspan=cols, sticky="w", pady=6)
            row += 1
        for t, names in groups:
            h = ttk.Frame(inner)
            h.grid(row=row, column=0, columnspan=cols, sticky="ew", pady=(8 if row else 0, 2))
            ttk.Label(h, text=t, font=self.F(9, "bold")).pack(side="left")
            gv = tk.BooleanVar()
            lab = ttk.Label(h, style="Hint.TLabel")

            def toggle_all(gv=gv, names=names):
                for x in names:
                    vars_[x].set(gv.get())
                refresh()
            ttk.Checkbutton(h, text="全选", variable=gv, command=toggle_all).pack(side="left", padx=(12, 0))
            lab.pack(side="left", padx=(10, 0))
            group_vars.append((gv, names, lab))
            row += 1
            for i, n in enumerate(names):
                v = vars_.get(n) or tk.BooleanVar(value=n in chosen)   # 同一个场在几组里共用一个勾选
                vars_[n] = v
                ttk.Checkbutton(inner, text=n, variable=v, command=refresh).grid(
                    row=row + i // cols, column=i % cols, sticky="w", padx=(18 if i % cols == 0 else 0, 18), pady=1)
            row += (len(names) - 1) // cols + 1
        if any_var is not None:
            def any_on():
                if any_var.get():
                    for v in vars_.values():
                        v.set(False)
                refresh()
            any_var.trace_add("write", lambda *a: None)
            inner.grid_slaves(row=0, column=0)[0].configure(command=any_on)
        ttk.Separator(inner).grid(row=row, column=0, columnspan=cols, sticky="ew", pady=8)
        bar = ttk.Frame(inner)
        bar.grid(row=row + 1, column=0, columnspan=cols, sticky="ew")
        summary = ttk.Label(bar, style="Hint.TLabel")

        def done():
            picked = [f["name"] for f in self.farms if vars_.get(f["name"]) and vars_[f["name"]].get()]
            if picked and len(picked) == len(self.farms) and key != LIST_GENETIC:
                var.set(ALL_FARMS)
            elif picked:
                var.set("、".join(picked))
            else:
                var.set(any_label or "")
            close()
            self._save_settings()

        def close(_e=None):
            try:
                pop.grab_release()
                pop.destroy()
            except tk.TclError:
                pass

        def edit():
            close()
            self._edit_list(key)

        def none_():
            for v in vars_.values():
                v.set(False)
            refresh()
        ttk.Button(bar, text="编辑场列表…", command=edit).pack(side="left")
        ttk.Button(bar, text="全不选", command=none_).pack(side="left", padx=6)
        ttk.Button(bar, text="确定", style="Accent.TButton", command=done).pack(side="right")
        summary.pack(side="right", padx=10)
        refresh()
        pop.update_idletasks()
        x, y = anchor.winfo_rootx(), anchor.winfo_rooty() + anchor.winfo_height() + 2
        sw_, sh_ = pop.winfo_screenwidth(), pop.winfo_screenheight()
        w, h = pop.winfo_reqwidth(), pop.winfo_reqheight()
        x, y = min(x, sw_ - w - 8), (y if y + h < sh_ - 40 else max(8, anchor.winfo_rooty() - h - 2))
        pop.geometry(f"+{x}+{y}")
        pop.lift()
        pop.focus_force()
        try:
            pop.grab_set()
        except tk.TclError:
            pass

        def outside(e):                            # 点面板外面：不保存，关掉
            px, py_ = pop.winfo_rootx(), pop.winfo_rooty()
            if not (px <= e.x_root < px + pop.winfo_width() and py_ <= e.y_root < py_ + pop.winfo_height()):
                close()
        pop.bind("<Button-1>", outside, add="+")
        pop.bind("<Escape>", close)
        pop.bind("<Return>", lambda e: done())

    def _goto_farm_settings(self):
        self.main_nb.select(self.settings_frame)
        try:
            self.farm_card.focus_set()
        except tk.TclError:
            pass

    def _refresh_farm_card(self):
        """设置页「场列表」卡片：总数、各类型个数、指定了账号的场、按类型列出场名。"""
        if not hasattr(self, "fc_total"):
            return
        groups = self._farm_groups()
        self.fc_total.configure(text=f"共 {len(self.farms)} 个场" if self.farms else "场列表是空的")
        for w in self.fc_chips.winfo_children():
            w.destroy()
        for t, ns in groups:
            tk.Label(self.fc_chips, text=f"{t} {len(ns)}", bg=C["seg"], fg=C["label"], font=self.F(9),
                     padx=8, pady=1).pack(side="left", padx=(10, 0))
        with_acct = [f for f in self.farms if f.get("account")]
        if with_acct:
            names = list(dict.fromkeys(f["account"] for f in with_acct))
            self.fc_acct.configure(text=f"{len(with_acct)} 个场指定了账号（{'、'.join(names)}）；其余用当前账号")
        elif self.farms:
            self.fc_acct.configure(text="都用当前账号")
        else:
            self.fc_acct.configure(text="点「编辑场列表…」添加场（可一次粘贴多个）")
        self.fc_names.configure(text="\n".join(f"{t}：{'、'.join(ns)}" for t, ns in groups))

    def _edit_farms(self):
        """共用场列表的表格编辑：场名、类型（可自定义）、账号；可多选后一起改类型 / 账号。"""
        dlg = tk.Toplevel(self.root)
        dlg.configure(bg=C["card"])
        dlg.title("编辑场列表")
        dlg.transient(self.root)
        dlg.grab_set()
        frm = ttk.Frame(dlg, padding=16)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(2, weight=1)
        ttk.Label(frm, text="场列表（猪只转移、母猪档案、遗传性状、系谱共用）", style="Title.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(frm, text="场名必须与平台上的名称完全一致；一个场可以有多个类型（如「母猪场、核心母猪场」），类型可以自己新建；"
                            "账号留空 = 用当前账号。按住 Ctrl / Shift 可多选，再在下面一起改；双击一行改它的类型。",
                  style="Hint.TLabel", wraplength=self.px(620), justify="left").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(2, 8))
        tv = ttk.Treeview(frm, columns=("name", "type", "acct"), show="headings", selectmode="extended", height=14)
        for c, t, w in (("name", "场名", 230), ("type", "类型", 190), ("acct", "账号", 150)):
            tv.heading(c, text=t, anchor="w")
            tv.column(c, width=self.px(w), anchor="w", stretch=c == "name")
        tv.grid(row=2, column=0, sticky="nsew")
        sb = ttk.Scrollbar(frm, orient="vertical", command=tv.yview)
        sb.grid(row=2, column=1, sticky="ns")
        tv.configure(yscrollcommand=sb.set)
        rows = [dict(f, types=list(f["types"])) for f in self.farms]
        types = list(self.farm_types)
        accts = self._account_names() if hasattr(self, "_account_names") else []
        show = lambda a: a or "（当前账号）"

        def fill(sel_names=()):
            tv.delete(*tv.get_children())
            for i, r in enumerate(rows):
                tv.insert("", "end", iid=str(i), values=(r["name"], "、".join(r["types"]) or NO_TYPE,
                                                         show(r["account"])))
            ids = [str(i) for i, r in enumerate(rows) if r["name"] in sel_names]
            if ids:
                tv.selection_set(ids)
                tv.see(ids[0])
            upd()

        # 添加场（可一次粘贴多个，用换行、逗号、顿号、分号隔开）
        add = ttk.Frame(frm)
        add.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        add.columnconfigure(1, weight=1)
        ttk.Label(add, text="添加场").grid(row=0, column=0, padx=(0, 8))
        new_var = tk.StringVar()
        ent = ttk.Entry(add, textvariable=new_var)
        ent.grid(row=0, column=1, sticky="ew")

        def do_add(_e=None):
            names = split_names(new_var.get())
            have = {r["name"] for r in rows}
            added = [n for n in dict.fromkeys(names) if n not in have and n not in (ALL_FARMS, G_ANY)]
            t0 = type_var.get().strip() or (types[0] if types else DEFAULT_FARM_TYPES[0])
            rows.extend({"name": n, "types": [t0], "account": ""} for n in added)
            if t0 not in types:
                types.append(t0)
                type_cb.configure(values=types)
            new_var.set("")
            fill(added)
        ent.bind("<Return>", do_add)
        ttk.Label(add, text="类型").grid(row=0, column=2, padx=(10, 4))
        type_var = tk.StringVar(value=types[0] if types else DEFAULT_FARM_TYPES[0])
        type_cb = ttk.Combobox(add, textvariable=type_var, values=types, width=12)
        type_cb.grid(row=0, column=3)
        ttk.Button(add, text="添加", command=do_add).grid(row=0, column=4, padx=(8, 0))
        ttk.Label(add, text="可一次粘贴多个场名", style="Hint.TLabel").grid(row=0, column=5, padx=(8, 0))

        def sel_idx():
            return sorted(int(i) for i in tv.selection())

        def move(d):
            sel = set(sel_idx())
            if not sel:
                return
            names = [rows[i]["name"] for i in sorted(sel)]
            for i in (sorted(sel) if d < 0 else sorted(sel, reverse=True)):
                j = i + d
                if 0 <= j < len(rows) and j not in sel:     # 顶到头的不动，其余一起挪一格
                    rows[i], rows[j] = rows[j], rows[i]
                    sel.discard(i)
                    sel.add(j)
            fill(names)

        def delete():
            idx = set(sel_idx())
            rows[:] = [r for i, r in enumerate(rows) if i not in idx]
            fill()
        ops = ttk.Frame(frm)
        ops.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        ttk.Button(ops, text="上移", command=lambda: move(-1)).pack(side="left")
        ttk.Button(ops, text="下移", command=lambda: move(1)).pack(side="left", padx=6)
        ttk.Button(ops, text="删除选中", style="Danger.TButton", command=delete).pack(side="left")

        # 选中的场一起改类型 / 账号
        bulk = ttk.Frame(frm)
        bulk.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        sel_lab = ttk.Label(bulk, text="", width=12)
        sel_lab.pack(side="left")
        type_btn = ttk.Button(bulk, text="设置类型…", command=lambda: self._farm_types_dialog(dlg, rows, sel_idx(),
                                                                                        types, after_types))
        type_btn.pack(side="left", padx=(8, 0))
        ttk.Label(bulk, text="账号").pack(side="left", padx=(16, 4))
        acct_var = tk.StringVar(value="（当前账号）")
        ttk.Combobox(bulk, textvariable=acct_var, values=["（当前账号）"] + accts, width=16).pack(side="left")

        def after_types(idx):
            type_cb.configure(values=types)
            fill([rows[i]["name"] for i in idx])

        def apply():
            idx = sel_idx()
            if not idx:
                return
            a = acct_var.get().strip()
            a = "" if a in ("（当前账号）", ACCT_AUTO) else a
            for i in idx:
                rows[i]["account"] = a
            fill([rows[i]["name"] for i in idx])
        apply_btn = ttk.Button(bulk, text="应用账号", style="Accent.TButton", command=apply)
        apply_btn.pack(side="left", padx=(8, 0))

        def upd(_e=None):
            idx = sel_idx()
            sel_lab.configure(text=f"选中 {len(idx)} 个场" if idx else "未选中场")
            for b_ in (apply_btn, type_btn):
                b_.state(["!disabled"] if idx else ["disabled"])
            if idx:                                  # 选中的场账号相同时，下面显示它
                r = rows[idx[0]]
                if all(rows[i]["account"] == r["account"] for i in idx):
                    acct_var.set(show(r["account"]))

        def dbl(e):
            it = tv.identify_row(e.y)
            if it:
                tv.selection_set([it])
                self._farm_types_dialog(dlg, rows, [int(it)], types, after_types)
        tv.bind("<Double-1>", dbl)
        tv.bind("<<TreeviewSelect>>", upd)
        tv.bind("<Delete>", lambda e: delete())

        def save():
            self.farms = rows
            used = [t for r in rows for t in r["types"]]
            self.farm_types = [t for t in types if t in used or t in DEFAULT_FARM_TYPES] or list(DEFAULT_FARM_TYPES)
            self._sync_farm_lists()
            self._refresh_farm_boxes()
            self._save_settings()
            self.status_var.set(f"场列表已保存，共 {len(rows)} 个场")
            dlg.destroy()
        bot = ttk.Frame(frm)
        bot.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(14, 0))
        ttk.Button(bot, text="取消", command=dlg.destroy).pack(side="right")
        ttk.Button(bot, text="保存", style="Accent.TButton", command=save).pack(side="right", padx=(0, 8))
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        fill()
        return dlg

    def _farm_types_dialog(self, parent, rows, idx, types, done):
        """给选中的场设置类型（可多个）：所有选中的场都有的类型打勾，部分有的标「（部分场）」，不动它就不改。"""
        if not idx:
            return
        dlg = tk.Toplevel(parent)
        dlg.configure(bg=C["card"])
        dlg.title("设置类型")
        dlg.transient(parent)
        dlg.grab_set()
        frm = ttk.Frame(dlg, padding=16)
        frm.pack(fill="both", expand=True)
        names = [rows[i]["name"] for i in idx]
        ttk.Label(frm, text=names[0] if len(names) == 1 else f"选中的 {len(names)} 个场", style="Title.TLabel").pack(
            anchor="w")
        ttk.Label(frm, text="勾上这个场属于的所有类型；一个场可以同时是「母猪场」和「核心母猪场」",
                  style="Hint.TLabel", wraplength=self.px(280), justify="left").pack(anchor="w", pady=(2, 8))
        box = ttk.Frame(frm)
        box.pack(fill="x")
        state = {}

        def add_row(t):
            have = sum(t in rows[i]["types"] for i in idx)
            v = tk.BooleanVar(value=have == len(idx))
            part = 0 < have < len(idx)
            state[t] = (v, v.get(), part)
            ttk.Checkbutton(box, text=t + ("（部分场）" if part else ""), variable=v).pack(anchor="w", pady=1)
        for t in types:
            add_row(t)
        nr = ttk.Frame(frm)
        nr.pack(fill="x", pady=(10, 0))
        ttk.Label(nr, text="新类型").pack(side="left")
        nv = tk.StringVar()
        ne = ttk.Entry(nr, textvariable=nv, width=14)
        ne.pack(side="left", padx=6)

        def new_type(_e=None):
            t = nv.get().strip()
            if t and t not in state and t not in (ALL_FARMS, G_ANY):
                types.append(t)
                add_row(t)
                state[t][0].set(True)
            nv.set("")
        ne.bind("<Return>", new_type)
        ttk.Button(nr, text="添加", command=new_type).pack(side="left")

        def ok():
            for t, (v, init, part) in state.items():
                if v.get() == init:                    # 没动过的不改（「部分场」不勾 = 保持原样）
                    continue
                for i in idx:
                    ts = rows[i]["types"]
                    if v.get() and t not in ts:
                        ts.append(t)
                    elif not v.get() and t in ts:
                        ts.remove(t)
            for i in idx:                              # 按类型列表的顺序排
                rows[i]["types"] = [t for t in types if t in rows[i]["types"]]
            dlg.destroy()
            done(idx)
        bot = ttk.Frame(frm)
        bot.pack(fill="x", pady=(14, 0))
        ttk.Button(bot, text="取消", command=dlg.destroy).pack(side="right")
        ttk.Button(bot, text="确定", style="Accent.TButton", command=ok).pack(side="right", padx=(0, 8))
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        return dlg

    def _edit_list(self, key):
        if self.running:
            return
        if key in self.farm_keys:
            return self._edit_farms()
        dlg = tk.Toplevel(self.root)
        dlg.configure(bg=C["card"])
        dlg.title(f"编辑场列表 · {key}")
        dlg.transient(self.root)
        dlg.grab_set()
        frm = ttk.Frame(dlg, padding=16)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=f"「{key}」的场列表", style="Title.TLabel").pack(anchor="w")
        ttk.Label(frm, text=("每行一个场名，必须与页面上「测定猪场」下拉里的名称完全一致。" if key == LIST_GENETIC
                             else "每行一个场名，必须与页面右上角场选择框里的名称完全一致。")
                  + "\n用「【账号】」开一组，下面的场都用这个账号，直到下一组；最上面没分组的场用当前账号：",
                  justify="left").pack(anchor="w", pady=(4, 0))
        txt = tk.Text(frm, width=40, height=14, font=self.F(10), relief="flat", borderwidth=0,
                      highlightthickness=1, highlightbackground=C["line"], highlightcolor=C["accent"],
                      padx=8, pady=6, selectbackground=C["select"])
        txt.pack(fill="both", expand=True, pady=(6, 8))
        txt.tag_configure("grp", foreground=C["accent"], font=self.F(10, "bold"))

        def paint(*_):
            """分组标题「【账号】」标成绿色粗体。"""
            txt.tag_remove("grp", "1.0", "end")
            for i, line in enumerate(txt.get("1.0", "end-1c").split("\n"), 1):
                if GROUP_RE.match(line):
                    txt.tag_add("grp", f"{i}.0", f"{i}.end")

        def put(text):
            txt.delete("1.0", "end")
            txt.insert("1.0", text)
            paint()
        put(format_farm_groups(self.lists[key], self.farm_acct.get(key)))
        txt.bind("<KeyRelease>", paint, add="+")
        txt.bind("<<Paste>>", lambda e: txt.after_idle(paint), add="+")
        txt.focus_set()
        bar = ttk.Frame(frm)
        bar.pack(fill="x")

        def copy_from(src):
            put(format_farm_groups(self.lists[src], self.farm_acct.get(src)))

        def save():
            names, acct = parse_farm_groups(txt.get("1.0", "end"), skip=(ALL_FARMS,))
            self.lists[key] = names
            self.farm_acct[key] = acct
            self._refresh_farm_boxes()
            self._save_settings()
            self._acct_hint()
            n_acct = len(set(acct.values()))
            self.status_var.set(f"「{key}」场列表已保存，共 {len(names)} 个场"
                                + (f"，其中 {len(acct)} 个场指定了账号（{n_acct} 个账号）" if acct else ""))
            dlg.destroy()

        # 不用手写：选中几行场名 → 归到某个账号（自动整理成分组格式）
        NONE = "（不指定，用当前账号）"
        helper = ttk.Frame(frm)
        helper.pack(fill="x", pady=(8, 0), side="bottom")
        hv = tk.StringVar(value=NONE)
        ttk.Label(helper, text="不用手写：选中几行场名，").pack(side="left")
        hcb = ttk.Combobox(helper, textvariable=hv, state="readonly", width=20,
                           values=[NONE] + self._account_names())
        hcb.pack(side="left", padx=4)

        def assign():
            try:
                a, b = txt.index("sel.first"), txt.index("sel.last")
            except tk.TclError:
                a = b = txt.index("insert")             # 没选中：就用光标所在的这一行
            lines = txt.get(f"{a} linestart", f"{b} lineend")
            picked = [n for line in lines.split("\n") if not GROUP_RE.match(line) for n in split_names(line)]
            if not picked:
                return
            names, acct = parse_farm_groups(txt.get("1.0", "end"), skip=(ALL_FARMS,))
            to = hv.get()
            for n in picked:
                if n not in names:
                    names.append(n)
                if to == NONE:
                    acct.pop(n, None)
                else:
                    acct[n] = to
            put(format_farm_groups(names, acct))
        ttk.Button(helper, text="把选中的场归到这个账号", command=assign).pack(side="left", padx=4)

        for o in [k for k in self.lists if k != key]:
            ttk.Button(bar, text=f"复制「{o}」", command=lambda o=o: copy_from(o)).pack(side="left", padx=(0, 4))
        ttk.Button(bar, text="取消", command=dlg.destroy).pack(side="right")
        ttk.Button(bar, text="保存", style="Accent.TButton", command=save).pack(side="right", padx=(0, 8))
        dlg.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dlg.winfo_height()) // 3
        dlg.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    # ================================================================ 任务列表 / 日志
    def _build_task_head(self, card):
        """任务卡片的标题行：「下载任务」、各状态的数量小标签、删除 / 清除。"""
        tb = ttk.Frame(card, padding=(16, 10, 12, 8))
        tb.grid(row=0, column=0, sticky="ew")
        ttk.Label(tb, text="下载任务", style="Section.TLabel").pack(side="left")
        self.stat_var = tk.StringVar(value="暂无任务")
        self.pill_anchor = ttk.Frame(tb)                  # 先建：后建的控件会盖在它上面
        self.pill_anchor.pack(side="left", padx=(10, 0))
        self.pills = {}
        for key, style_ in (("all", "Pill"), ("ok", "PillOk"), ("run", "PillRun"), ("skip", "PillSkip"),
                            ("fail", "PillFail")):
            v = tk.StringVar()
            lab = ttk.Label(tb, textvariable=v, style=f"{style_}.TLabel")
            self.pills[key] = (v, lab)
        self.count_var = tk.StringVar(value="")
        ttk.Label(tb, textvariable=self.count_var, style="Hint.TLabel").pack(side="left", padx=(12, 0))
        b3 = ttk.Button(tb, text="清空列表", style="Link.TButton", command=self._clear_tasks)
        b3.pack(side="right")
        ttk.Label(tb, text="·", style="Hint.TLabel").pack(side="right")
        b2 = ttk.Button(tb, text="清除已完成", style="Link.TButton", command=self._clear_done)
        b2.pack(side="right")
        ttk.Label(tb, text="·", style="Hint.TLabel").pack(side="right")
        b1 = ttk.Button(tb, text="删除选中", style="Link.TButton", command=self._del_selected)
        b1.pack(side="right")
        self.lock_widgets += [b1, b2, b3]

    def _show_pills(self, counts):
        """按数量显示小标签（0 的不显示）。"""
        for v, lab in self.pills.values():
            lab.pack_forget()
        for key, text in (("all", "共 {}"), ("ok", "完成 {}"), ("run", "进行中 {}"), ("skip", "跳过 {}"),
                          ("fail", "失败 {}")):
            n = counts.get(key, 0)
            if n:
                v, lab = self.pills[key]
                v.set(text.format(n))
                lab.pack(in_=self.pill_anchor, side="left", padx=(0, 6))

    def _build_task_list(self, outer):
        f = ttk.Frame(outer)
        outer.add(f, weight=3)
        f.rowconfigure(0, weight=1)
        f.columnconfigure(0, weight=1)
        cols = ("seq", "kind", "desc", "acct", "status", "count", "elapsed", "file")
        heads = {"seq": "#", "kind": "功能", "desc": "任务内容", "acct": "账号", "status": "状态", "count": "数量（条）",
                 "elapsed": "耗时", "file": "保存位置 / 说明"}
        # 最后一列会自动拉宽填满（_fill_tree_width）；这里只是最小宽度，不让表格把窗口撑得太宽
        widths = {"seq": 42, "kind": 100, "desc": 320, "acct": 110, "status": 110, "count": 100, "elapsed": 72,
                  "file": 220}
        self.col_widths = widths
        box = tk.Frame(f, bg=C["card"], highlightthickness=0)
        box.grid(row=0, column=0, sticky="nsew")
        box.rowconfigure(0, weight=1)
        box.columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(box, columns=cols, show="headings", height=4, selectmode="extended")
        for c in cols:
            self.tree.heading(c, text=heads[c], anchor="w" if c in ("file", "desc") else "center")
            # 列不自动挤压：内容放不下时出现左右滚动条（也可 Shift + 滚轮左右滑动）
            self.tree.column(c, width=int(self.px(widths[c]) * self.zoom), minwidth=self.px(36),
                             anchor="w" if c in ("file", "desc") else "center", stretch=False)
        self.tree.tag_configure("odd", background=C["stripe"])          # 先配：后配的标签优先，状态底色盖过斑马纹
        self.tree.tag_configure("batch", foreground=C["muted"], background=C["head"])     # 按账号分批的标题行
        for st, color in STATE_COLOR.items():
            if st in STATE_BG:
                self.tree.tag_configure(st, foreground=color, background=STATE_BG[st])
            else:
                self.tree.tag_configure(st, foreground=color)
        sb = ttk.Scrollbar(box, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(box, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.tree.bind("<Configure>", lambda e: self._fill_tree_width())
        self.tree.bind("<Shift-MouseWheel>", lambda e: self.tree.xview_scroll(-1 if e.delta > 0 else 1, "units"))
        self.tree.bind("<Shift-Button-4>", lambda e: self.tree.xview_scroll(-1, "units"))
        self.tree.bind("<Shift-Button-5>", lambda e: self.tree.xview_scroll(1, "units"))
        self.tree.bind("<Double-1>", self._on_tree_double)
        self.tree.bind("<Delete>", lambda e: self._del_selected())

    def _fill_tree_width(self):
        """窗口比表格宽时，把最后一列拉宽填满；比表格窄时保持列宽、用左右滚动条。"""
        try:
            avail = self.tree.winfo_width()
            if avail <= 1:
                return
            others = sum(self.tree.column(c, "width") for c in self.col_widths if c != "file")
            base = int(self.px(self.col_widths["file"]) * self.zoom)
            self.tree.column("file", width=max(base, avail - others - 6))
        except tk.TclError:
            pass

    def _build_log(self, outer):
        """运行日志：平时收成一行（只显示最新一条），点开在任务列表下面显示全部，可拖动分隔条调高度。"""
        tk.Frame(outer, bg=C["card_border"], height=1).grid(row=2, column=0, sticky="ew")
        bar = tk.Frame(outer, bg=C["log_bg"], highlightthickness=0)
        bar.grid(row=3, column=0, sticky="ew")
        inner = ttk.Frame(bar, style="LogBar.TFrame", padding=(16, 6))
        inner.pack(fill="x")
        self.log_toggle = ttk.Label(inner, text="运行日志 ▸", style="LogBar.TLabel", cursor="hand2")
        self.log_toggle.pack(side="left")
        self.log_last = tk.StringVar(value="")
        last = ttk.Label(inner, textvariable=self.log_last, style="LogLine.TLabel", cursor="hand2")
        self.log_last_label = last
        last.pack(side="left", padx=(12, 0), fill="x", expand=True)
        for w in (self.log_toggle, last):
            w.bind("<Button-1>", lambda e: self._toggle_log())
        b = ttk.Label(inner, text="打开数据文件夹", style="LogBarHint.TLabel", cursor="hand2")
        b.pack(side="right")
        b.bind("<Button-1>", lambda e: _open_path(DATA_DIR))
        ttk.Label(inner, text="|", style="LogBarHint.TLabel").pack(side="right", padx=8)
        c = ttk.Label(inner, text="清空", style="LogBarHint.TLabel", cursor="hand2")
        c.pack(side="right")
        c.bind("<Button-1>", lambda e: self._clear_log())

        f = ttk.Frame(self.paned, padding=(0, 0, 0, 0))
        self.log_pane = f
        f.rowconfigure(0, weight=1)
        f.columnconfigure(0, weight=1)
        box = tk.Frame(f, bg=C["log_bg"], highlightthickness=1, highlightbackground=C["card_border"])
        box.grid(row=0, column=0, sticky="nsew")
        box.rowconfigure(0, weight=1)
        box.columnconfigure(0, weight=1)
        self.log_text = tk.Text(box, height=4, state="disabled", wrap="word", relief="flat", borderwidth=0,
                                highlightthickness=0, font=self.F(9, "mono"), background=C["log_bg"],
                                foreground=C["log_fg"], insertbackground=C["log_fg"], padx=8, pady=6,
                                selectbackground=C["select"], spacing1=1)
        self.log_text.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(box, orient="vertical", command=self.log_text.yview)
        sb.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=sb.set)
        self.log_text.tag_configure("time", foreground=C["log_time"])
        self.log_text.tag_configure("err", foreground=LOG_COLOR["err"])
        self.log_text.tag_configure("ok", foreground=LOG_COLOR["ok"])
        self.log_text.tag_configure("warn", foreground=LOG_COLOR["warn"])
        self.log_text.tag_configure("head", foreground=LOG_COLOR["head"], font=self.F(9, "mono", "bold"))
        self.log_open = False
        if self.settings.get("log_open"):
            self._toggle_log()

    def _toggle_log(self, open_=None):
        want = (not self.log_open) if open_ is None else open_
        if want == self.log_open:
            return
        self.log_open = want
        if want:
            self.paned.add(self.log_pane, weight=2)
            self.root.after(30, self._restore_sash)
            self.root.after(60, lambda: self.log_text.see("end"))
        else:
            try:
                self.settings["sash_ratio"] = self._sash_ratio()
            except Exception:
                pass
            self.paned.forget(self.log_pane)
        self.log_toggle.configure(text="运行日志 ▾" if want else "运行日志 ▸")

    def _clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _build_bottom_bar(self, outer):
        bar = ttk.Frame(outer, style="Page.TFrame")
        bar.grid(row=2, column=0, sticky="ew", pady=(14, 0))
        bar.columnconfigure(1, weight=1)
        prog = ttk.Frame(bar, style="Page.TFrame")
        prog.grid(row=0, column=0, sticky="w")
        self.progress = ttk.Progressbar(prog, mode="determinate", length=self.px(220),
                                        style="Accent.Horizontal.TProgressbar")
        self.progress.pack(side="left")
        self.pct_var = tk.StringVar(value="")
        ttk.Label(prog, textvariable=self.pct_var, style="Page.TLabel", width=5).pack(side="left", padx=(8, 0))
        self.sched_var = tk.StringVar()
        self.sched_chip = ttk.Label(bar, textvariable=self.sched_var, style="PageHint.TLabel", cursor="hand2")
        self.sched_chip.bind("<Button-1>", lambda e: self._edit_schedule())
        self.status_var = tk.StringVar(value="就绪")
        st = ttk.Label(bar, textvariable=self.status_var, style="Page.TLabel", justify="left")
        st.grid(row=0, column=1, sticky="ew", padx=8)
        # 文字太长时自动换成两行，不会被右边的按钮挡住
        st.bind("<Configure>", lambda e: st.configure(wraplength=max(e.width - 4, 80)))
        b_sch = ttk.Button(bar, text="定时下载", style="Win.TButton", command=self._edit_schedule)
        b_sch.grid(row=0, column=2, padx=(0, 8))
        self.lock_widgets.append(b_sch)
        ttk.Button(bar, text="打开下载目录", style="Win.TButton", command=self._open_dir).grid(
            row=0, column=3, padx=(0, 8))
        self.stop_btn = ttk.Button(bar, text="停止", style="Win.Danger.TButton", command=self._stop,
                                   state="disabled")
        self.stop_btn.grid(row=0, column=4, padx=(0, 8))
        self.start_btn = ttk.Button(bar, text="▶  开始下载", style="Win.Big.Accent.TButton", command=self._start)
        self.start_btn.grid(row=0, column=5)

    def _fit_window(self):
        """打开时的窗口大小：按内容来，不铺满屏幕——宽度刚好放下各页的条件和按钮，
        高度在内容之外给任务列表多留大约 5 行；屏幕放不下时再缩到屏幕可用区域。想要大窗口点「最适窗口」或最大化。"""
        self.root.update_idletasks()
        x0, y0, aw, ah = self._work_area(self.root)
        frame_w, frame_h = self.px(16), self.px(40)              # 窗口边框 + 标题栏
        max_w, max_h = aw - frame_w, ah - frame_h
        rows = 5 * self._row_h()
        w = min(max(int(self.px(1080) * self.zoom), self.root.winfo_reqwidth()), max_w)
        h = min(max(self.root.winfo_reqheight() + rows, int(self.px(640) * self.zoom)), max_h)
        x = x0 + max((aw - w - frame_w) // 2, 0)
        y = y0 + max((ah - h - frame_h) // 2, 0)
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        self.root.minsize(min(self.px(900), max_w), min(self.px(600), max_h))

    @staticmethod
    def _work_area(root):
        """屏幕可用区域（去掉任务栏）：(x, y, 宽, 高)。"""
        if os.name == "nt":
            try:
                import ctypes
                from ctypes import wintypes
                r = wintypes.RECT()
                if ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(r), 0):   # SPI_GETWORKAREA
                    # 程序已声明 DPI 感知，得到的是物理像素，与 Tk 的坐标一致
                    return r.left, r.top, r.right - r.left, r.bottom - r.top
            except Exception:
                pass
        return 0, 0, root.winfo_screenwidth(), root.winfo_screenheight() - 60

    def _best_fit(self):
        """最适窗口：按屏幕可用区域调整窗口大小和位置 —— 高度占满（任务列表和日志能多显示几行），
        宽度按内容来；内容在当前缩放下放不下时自动把缩放调小一档，直到放得下。"""
        try:
            if self.root.state() == "zoomed":
                self.root.state("normal")
        except tk.TclError:
            pass
        try:
            self.root.attributes("-zoomed", False)      # Linux 下的最大化
        except tk.TclError:
            pass
        x0, y0, aw, ah = self._work_area(self.root)
        frame_w, frame_h = self.px(16), self.px(34)      # 窗口边框 + 标题栏
        max_w, max_h = aw - frame_w, ah - frame_h

        def need():
            """放得下所需的最小尺寸：任务列表 / 日志可以伸缩（各自有滚动条），只给它们留最小高度；
            宽度按其他区域（设置、添加任务、底部按钮栏）来算，表格太宽有横向滚动条。"""
            self.root.update_idletasks()
            outer = self.paned.master
            others = [w for w in outer.grid_slaves() if w is not self.paned]
            rw = max([w.winfo_reqwidth() for w in others] + [0]) + self.px(36)
            rh = self.root.winfo_reqheight() - self.paned.winfo_reqheight() + int(self.px(240) * self.zoom)
            return rw, rh

        # 1) 先回到 100%（之前因为屏幕小缩过的话）；2) 还放不下再逐档缩小
        target = max(z for z in self.ZOOMS if z <= max(self.zoom, 1.0))
        self._set_zoom(target)
        rw, rh = need()
        while (rw > max_w or rh > max_h) and self.zoom > self.ZOOMS[0]:
            self._zoom_step(-1)
            rw, rh = need()
        w = min(max(int(self.px(1280) * self.zoom), rw), max_w)
        h = max_h
        x = x0 + max((aw - w - frame_w) // 2, 0)
        self.root.geometry(f"{w}x{h}+{x}+{y0}")
        self.root.after(120, self._restore_sash)
        self.status_var.set("已调整为最适窗口" + (f"（缩放 {round(self.zoom * 100)}%）" if self.zoom < 1.0 else ""))

    def _row_values(self, t, seq):
        info = os.path.basename(t["path"]) if t["path"] else t.get("note", "")
        return (seq, KINDS[t["kind"]][0], t["desc"], t.get("account", ""), STATE_TEXT.get(t["state"], t["state"]),
                t["count"], t["elapsed"], info)

    def _render(self, t):
        if t in self.tasks:
            i = self.tasks.index(t)
            self.tree.item(t["iid"], values=self._row_values(t, i + 1),
                           tags=(t["state"],) + (("odd",) if i % 2 else ()))

    def _refresh_count(self):
        n = len(self.tasks)
        if not n:
            self.stat_var.set("暂无任务")
            self._show_pills({})
            self.count_var.set("在上方选好条件，点「＋ 添加到任务列表」")
            return
        ok = sum(1 for t in self.tasks if t["state"] in ("ok", "empty"))
        skip = sum(1 for t in self.tasks if t["state"] == "skip")
        fail = sum(1 for t in self.tasks if t["state"] == "fail")
        run = sum(1 for t in self.tasks if t["state"] == "start")
        rows = sum(t.get("n") or 0 for t in self.tasks if t["state"] == "ok")
        kinds = [KINDS[k][0] for k in KIND_ORDER if any(t["kind"] == k for t in self.tasks)]
        self.stat_var.set(f"共 {n} 个  ·  完成 {ok}" + (f"  ·  跳过 {skip}" if skip else "")
                          + (f"  ·  失败 {fail}" if fail else "")
                          + (f"  ·  已下载 {rows:,} 条" if rows else ""))
        self._show_pills({"all": n, "ok": ok, "run": run, "skip": skip, "fail": fail})
        self.count_var.set((f"已下载 {rows:,} 条  ·  " if rows else "") + "、".join(kinds))

    def _add(self, kind, desc, account=None, **params):
        """返回 (任务, 是否新添加)；同样的任务（含账号）已在列表里时返回已有的那个。
        account：这个任务用哪个账号下载；不给 = 当前账号（设置 › 账号 里选中的）。"""
        account = (account or self._current_account()).strip()
        key = (kind,) + tuple(sorted(params.items())) + (("account", account),)
        old = next((t for t in self.tasks if t["key"] == key), None)
        if old is not None:
            return old, False
        t = dict(params, kind=kind, key=key, desc=desc, state="wait", path="", count="", elapsed="", note="",
                 n=None, account=account)
        t["iid"] = self.tree.insert("", "end", values=self._row_values(t, len(self.tasks) + 1), tags=("wait",))
        self.tasks.append(t)
        self._regroup()
        return t, True

    # ---------------------------------------------------------------- 多个账号：任务按场用不同账号
    def _current_account(self):
        return self.user_var.get().strip() if hasattr(self, "user_var") else ""

    def _account_names(self):
        names = [a["user"] for a in self.accounts]
        cur = self._current_account()
        return names + ([cur] if cur and cur not in names else [])

    def _acct_for(self, kind, list_key, farm):
        """这个功能、这个场的任务用哪个账号：页签上「账号」选了具体账号就用它；
        选「按场自动选」时用场列表里给这个场指定的账号，没指定就用当前账号。"""
        row = self.acct_rows.get(kind)
        v = row[0].get().strip() if row else ACCT_AUTO
        if v and v != ACCT_AUTO:
            return v
        return (self.farm_acct.get(list_key) or {}).get(farm) or self._current_account()

    def _acct_row(self, f, row, kind, farms_fn, span=1):
        """在页签表单的第 row 行插入「账号」一行（原来这一行及以下的控件往下挪一行）。
        farms_fn() -> [(场列表名, 场名), ...]：当前选的场，用来显示按场自动选的结果。"""
        for w in f.grid_slaves():
            gi = w.grid_info()
            if int(gi["row"]) >= row:
                w.grid_configure(row=int(gi["row"]) + 1)
        ttk.Label(f, text="账号").grid(row=row, column=0, sticky="w", padx=(0, 10), pady=3)
        r = ttk.Frame(f)
        r.grid(row=row, column=1, columnspan=span, sticky="ew", pady=3)
        v = tk.StringVar(value=ACCT_AUTO)
        cb = ttk.Combobox(r, textvariable=v, state="readonly", width=16)
        cb.configure(postcommand=lambda: cb.configure(values=[ACCT_AUTO] + self._account_names()))
        cb.pack(side="left")
        # width=1：说明文字不撑宽这一列（太长时截断，不会盖到右边的国标编码框上），完整内容鼠标悬停看
        hint = ttk.Label(r, text="", style="Hint.TLabel", width=1)
        hint.pack(side="left", padx=(10, 0), fill="x", expand=True)
        self._hover_tip(hint)
        self.acct_rows[kind] = (v, farms_fn, hint)
        v.trace_add("write", lambda *a: self._acct_hint(kind))
        self.lock_widgets.append(cb)

    def _space_rows(self, f):
        """表单各行上下留 3 像素：输入框、日期框和灰色快捷按钮一样高（27），不留空就上下贴在一起。"""
        for w in f.grid_slaves():
            gi = w.grid_info()
            if int(gi.get("column", 0)) >= 1 and str(gi.get("pady", "0")) in ("0", "0 0"):
                w.grid_configure(pady=3)

    def _add_acct_rows(self):
        """各下载页签加「账号」一行（不同场用不同账号时按场自动选）。"""
        tabs = [self.nb.nametowidget(t) for t in self.nb.tabs()]
        one = lambda key, var: (lambda: [(key, fm) for fm in self._parse_farms(var.get(), key)])
        self._acct_row(tabs[0], 1, "report", one(LIST_REPORT, self.r_org))
        self._acct_row(tabs[1], 2, "transfer", one(LIST_TRANSFER, self.t_farm))

        def sow_farms():
            return [(st, fm) for st in sw.STAGE_NAMES if self.stage_vars[st].get()
                    for fm in self._parse_farms(self.stage_farm_vars[st].get(), st)]
        self._acct_row(tabs[2], len(sw.STAGE_NAMES), "sow", sow_farms, span=4)

        def genetic_farms():
            fm = self.g_farm.get().strip()
            return [] if fm in ("", G_ANY) else [(LIST_GENETIC, x) for x in self._parse_farms(fm, LIST_GENETIC)]
        self._acct_row(tabs[3], 2, "genetic", genetic_farms)
        self._acct_row(tabs[4], 2, "ebv", lambda: [])
        self._acct_row(tabs[5], 3, "pedigree", one(LIST_PEDIGREE, self.p_farm))
        for t in tabs:
            self._space_rows(t)
        watch = [self.r_org, self.t_farm, self.g_farm, self.p_farm, self.user_var]
        watch += list(self.stage_vars.values()) + list(self.stage_farm_vars.values())
        for var in watch:
            var.trace_add("write", lambda *a: self.root.after_idle(self._acct_hint))
        self._acct_hint()
        self.nb.fit_height()

    def _hover_tip(self, label):
        """鼠标停在（可能被截断的）说明文字上时，浮出完整内容。"""
        tip = {}

        def show(_e):
            text = str(label.cget("text"))
            if not text or label.winfo_width() >= tkfont.Font(font=label.cget("font") or self.F(9)).measure(text):
                return
            w = tk.Toplevel(self.root)
            w.overrideredirect(True)
            w.configure(bg=C["border"])
            ttk.Label(w, text=text, padding=(8, 4), wraplength=self.px(420)).pack(padx=1, pady=1)
            w.geometry(f"+{label.winfo_rootx()}+{label.winfo_rooty() + label.winfo_height() + 4}")
            tip["w"] = w

        def hide(_e):
            w = tip.pop("w", None)
            if w is not None:
                w.destroy()
        label.bind("<Enter>", show)
        label.bind("<Leave>", hide)

    def _acct_hint(self, kind=None):
        """「账号」一行右边的说明：按场自动选时每个场会用哪个账号。"""
        for k in ([kind] if kind else list(self.acct_rows)):
            v, farms_fn, hint = self.acct_rows[k]
            try:
                farms = farms_fn() or []
            except Exception:
                farms = []
            cur = self._current_account() or "（未填）"
            if v.get() and v.get() != ACCT_AUTO:
                text = f"这里添加的任务都用「{v.get()}」"
            elif not farms:
                text = f"用当前账号「{cur}」；场列表里指定了账号的场用指定的账号"
            else:
                used = {}
                for key, fm in farms:
                    used.setdefault(self._acct_for(k, key, fm), []).append(fm)
                if len(used) == 1:
                    a, fms = next(iter(used.items()))
                    src = "场列表里指定" if any((self.farm_acct.get(key) or {}).get(fm) for key, fm in farms) \
                        else "当前账号"
                    text = (f"按场自动选：{fms[0]} → {a}（{src}）" if len(fms) == 1
                            else f"按场自动选：{len(fms)} 个场都用「{a}」（{src}）")
                else:
                    text = "按场自动选：" + "、".join(f"「{a}」{len(fms)} 个场" for a, fms in used.items()) \
                        + "，添加后按账号分开"
            try:
                hint.configure(text=text)
            except tk.TclError:
                pass

    def _regroup(self):
        """任务列表里有不止一个账号时：同一账号的任务排在一起，每组前面加一行「第 n 批：账号（几个任务）」。"""
        for iid in getattr(self, "group_rows", []):
            if self.tree.exists(iid):
                self.tree.delete(iid)
        self.group_rows = []
        groups = group_accounts(self.tasks, self._current_account())
        if len(groups) > 1:
            self.tasks = [t for _, ts in groups for t in ts]
        pos = 0
        for bi, (acct, ts) in enumerate(groups, 1):
            if len(groups) > 1:
                iid = self.tree.insert("", pos, values=("", "", f"第 {bi} 批：{acct or '（未填账号）'}（{len(ts)} 个任务）",
                                                       "", "", "", "", ""), tags=("batch",))
                self.group_rows.append(iid)
                pos += 1
            for t in ts:
                self.tree.move(t["iid"], "", pos)
                pos += 1
        for t in self.tasks:
            self._render(t)

    def _after_add(self, added, dup):
        self._refresh_count()
        self._save_settings()
        self.status_var.set(f"已添加 {added} 个任务" + (f"，跳过 {dup} 个重复任务" if dup else ""))

    def _reseq(self):
        self._regroup()
        self._refresh_count()

    def _del_selected(self):
        if self.running:
            return
        sel = set(self.tree.selection())
        if not sel:
            return
        self.tree.delete(*sel)
        self.tasks = [t for t in self.tasks if t["iid"] not in sel]
        self._reseq()

    def _clear_tasks(self):
        if self.running or not self.tasks:
            return
        self.tree.delete(*self.tree.get_children())
        self.tasks.clear()
        self.group_rows = []
        self._refresh_count()
        self.status_var.set("已清空任务列表")

    def _clear_done(self):
        if self.running:
            return
        done = [t for t in self.tasks if t["state"] in ("ok", "empty", "skip")]
        if done:
            self.tree.delete(*[t["iid"] for t in done])
            self.tasks = [t for t in self.tasks if t not in done]
            self._reseq()

    def _auto_clear_done(self):
        """切换功能页签时：任务都跑完了（没有在跑、也没有等待中的），自动清掉成功的任务，失败的留着方便重试。"""
        if (self.running or not getattr(self, "auto_clear_var", None) or not self.auto_clear_var.get()
                or not self.tasks):
            return
        if any(t["state"] in ("wait", "start") for t in self.tasks):
            return                                    # 还有没跑的：可能是刚加进来准备一起下载的
        n = sum(t["state"] in ("ok", "empty", "skip") for t in self.tasks)
        if n:
            self._clear_done()
            self._refresh_count()
            self._append_log(f"任务已全部跑完，切换页签时自动清除了 {n} 个成功的任务")

    def _on_tree_double(self, _event):
        iid = self.tree.focus()
        t = next((t for t in self.tasks if t["iid"] == iid), None)
        if t and t["path"] and os.path.exists(t["path"]):
            _open_path(t["path"])

    # ================================================================ 设置
    def _sash_ratio(self):
        if not getattr(self, "log_open", False):
            return self.settings.get("sash_ratio")
        try:
            total = self.paned.winfo_height()
            return round(self.paned.sashpos(0) / total, 3) if total > 0 else self.settings.get("sash_ratio")
        except Exception:
            return self.settings.get("sash_ratio")

    def _restore_sash(self):
        """任务列表 / 日志的分隔位置：恢复上次拖动的比例，没有时任务列表占 58%。"""
        if not getattr(self, "log_open", False):
            return
        try:
            self.root.update_idletasks()
            total = self.paned.winfo_height()
            if total <= 0:
                return
            ratio = self.settings.get("sash_ratio")
            ratio = ratio if isinstance(ratio, (int, float)) and 0.15 < ratio < 0.9 else 0.58
            self.paned.sashpos(0, max(self.px(120), min(int(total * ratio), total - self.px(110))))
        except Exception:
            pass

    # ---------------------------------------------------------------- 保存方式
    def _folder_mode(self):
        return FOLDER_LABELS.get(self.folder_mode_var.get(), "full")

    def _kind_dir(self, root, kind):
        """某个功能的保存目录：「直接保存到所选文件夹」时就是所选文件夹本身，否则是 所选文件夹\\功能名。"""
        root = os.path.abspath(root)
        return root if self._folder_mode() == "flat" else os.path.join(root, KINDS[kind][0])

    def _apply_folder_config(self):
        mode = self._folder_mode()
        core.CONFIG["FLAT"] = mode == "flat"
        core.CONFIG["DATE_FOLDERS"] = mode == "full"
        for _, mod in KINDS.values():       # 各功能的 CONFIG 是叠在 core.CONFIG 上的，去掉以前写在上层的旧值
            maps = getattr(mod.CONFIG, "maps", None)
            if maps and maps[0] is not core.CONFIG:
                maps[0].pop("DATE_FOLDERS", None)
                maps[0].pop("FLAT", None)

    def _save_settings(self):
        ym = self._ym()
        try:
            tab = self.nb.index_current()
        except Exception:
            tab = 0
        self.settings.update({
            "download_dir": self.dir_var.get().strip(),
            "accounts": list(getattr(self, "accounts", [])),
            "fpf_after": {k: v.get() for k, v in getattr(self, "after_vars", {}).items()},
            "theme": getattr(self, "theme_choice", "light"),
            "tz": clock.offset(),
            "account_last": self.user_var.get().strip() if self._account(self.user_var.get())
            else self.settings.get("account_last", ""),
            "fav_dirs": list(self.fav_dirs),
            "report_refresh_months": self._apply_refresh_months() if hasattr(self, "r_recent") else 1,
            "headless": bool(self.headless_var.get()),
            "keep_login": bool(self.keep_login_var.get()),
            "auto_clear_done": bool(self.auto_clear_var.get()) if hasattr(self, "auto_clear_var") else True,
            "api_mode": bool(self.api_var.get()),
            "folder_mode": self._folder_mode(),
            "dir_modes": getattr(self, "dir_modes", {}),
            "date_folders": self._folder_mode() == "full",
            "sash_ratio": self._sash_ratio(),
            "zoom": self.zoom,
            "log_open": bool(getattr(self, "log_open", False)),
            "tab": tab,
            "lists": self.lists,
            "farm_accounts": {k: v for k, v in getattr(self, "farm_acct", {}).items() if v},
            # type：第一个类型，给 v1.15.0 读（降级时不丢）
            "farms": [dict(f, type=(f["types"] or [NO_TYPE])[0]) for f in getattr(self, "farms", [])],
            "farm_types": getattr(self, "farm_types", DEFAULT_FARM_TYPES),
            "report_fields": [k for k, v in self.rf_vars.items() if v.get()],
            "report_org": self.r_org.get().strip(),
            "report_last": {"start": self.r_start.get().strip(), "end": self.r_end.get().strip()},
            "split_month": bool(self.split_var.get()),
            "combo_side_open": getattr(self, "cg_side_open", True),
            "gilt_last": ({"farm": self.cg_farm.get().strip(), "src_type": self.cg_src.get(),
                           "trait": self.cg_trait.get(), "growth": bool(self.cg_growth.get()),
                           "ebv": bool(self.cg_ebv.get()), "fmt": self._gilt_fmt(),
                           "keep_raw": bool(self.cg_raw.get())} if hasattr(self, "cg_farm") else {}),
            "transfer_last": {"farm": self.t_farm.get().strip(),
                              **({"y1": ym[0], "m1": ym[1], "y2": ym[2], "m2": ym[3]} if ym else {})},
            "sow_stages": [k for k, v in self.stage_vars.items() if v.get()],
            "sow_stage_farms": {k: v.get() for k, v in self.stage_farm_vars.items()},
            "pedigree_last": {"farm": self.p_farm.get().strip(), "status": self.p_status.get()}
            if hasattr(self, "p_farm") else {},
            "genetic_last": {"trait": self.g_trait.get(), "farm": self.g_farm.get().strip(),
                             "mode": self.g_mode.get(), "start": self.g_start.get().strip(),
                             "end": self.g_end.get().strip(), "split": bool(self.g_split.get())},
            "schedule": self.sched,
        })
        try:
            tmp = SETTINGS_PATH + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(self.settings, f, ensure_ascii=False, indent=2)
            os.replace(tmp, SETTINGS_PATH)
        except Exception:
            pass

    def _prefill_credentials(self):
        """启动时填账号：上次用的已保存账号 → .env / 环境变量 → 第一个已保存的账号。"""
        last = str(self.settings.get("account_last") or "").strip()
        if last and self._account(last) and self._pick_account(last):
            return
        try:
            u, p = core.load_credentials()
            self.user_var.set(u)
            self.pwd_var.set(p)
            return
        except (SystemExit, Exception):
            pass
        for a in self.accounts:
            if self._pick_account(a["user"]):
                return
        if last:
            self.user_var.set(last)

    # ---------------------------------------------------------------- 多个账号
    def _account(self, user):
        user = (user or "").strip()
        return next((a for a in self.accounts if a.get("user") == user), None)

    def _fill_accounts(self):
        self.user_cb.configure(values=[a["user"] for a in self.accounts])

    def _pick_account(self, user, only_if_empty=False):
        """选中一个已保存的账号：填上它的密码。返回是否填上了密码。"""
        a = self._account(user)
        if a is None or (only_if_empty and self.pwd_var.get()):
            return False
        pwd = core.decrypt_password(a.get("pwd") or "")
        self.user_var.set(a["user"])
        if pwd:
            self.pwd_var.set(pwd)
            return True
        if not only_if_empty:
            self.pwd_var.set("")
        return False

    def _save_account(self):
        user, pwd = self.user_var.get().strip(), self.pwd_var.get()
        if not user:
            messagebox.showwarning("没有保存", "请先填写账号", parent=self.root)
            return
        blob = core.encrypt_password(pwd) if pwd else ""
        a = self._account(user)
        if a is None:
            self.accounts.append({"user": user, "pwd": blob})
        else:
            a["pwd"] = blob
        self.settings["account_last"] = user
        self._save_settings()
        if pwd and not blob:
            msg = f"已保存账号「{user}」。这台电脑不能加密保存密码，密码没有保存，每次需要重新填写。"
        elif not pwd:
            msg = f"已保存账号「{user}」（没有填密码，所以没有保存密码）。"
        else:
            msg = f"已保存账号「{user}」和密码（密码加密保存，只有这台电脑的当前 Windows 用户能用）。"
        self.status_var.set(msg)
        self._append_log(msg)

    def _delete_account(self):
        user = self.user_var.get().strip()
        if self._account(user) is None:
            messagebox.showinfo("删除账号", f"「{user or '（空）'}」不是已保存的账号", parent=self.root)
            return
        if not messagebox.askyesno("删除账号", f"删除已保存的账号「{user}」和它的密码吗？", parent=self.root):
            return
        self.accounts = [a for a in self.accounts if a.get("user") != user]
        if self.settings.get("account_last") == user:
            self.settings["account_last"] = self.accounts[0]["user"] if self.accounts else ""
        self.pwd_var.set("")
        self._save_settings()
        self.status_var.set(f"已删除账号「{user}」")

    def _toggle_pwd(self):
        hidden = bool(self.pwd_entry.cget("show"))
        self.pwd_entry.configure(show="" if hidden else "•")
        self.pwd_btn.configure(text="隐藏" if hidden else "显示")

    def _browse_dir(self):
        cur = self.dir_var.get().strip()
        start = cur if os.path.isdir(cur) else os.path.dirname(cur) if os.path.isdir(os.path.dirname(cur)) \
            else os.path.expanduser("~")
        d = filedialog.askdirectory(initialdir=start, title="选择默认保存目录", parent=self.root)
        if not d:
            return False
        d = os.path.normpath(d)
        if not dir_usable(d):
            messagebox.showwarning("提示", f"无法写入「{d}」，请换一个文件夹。")
            return False
        self.dir_var.set(d)
        self._save_dir_now()
        return True

    @staticmethod
    def _dir_key(d):
        return os.path.normcase(os.path.normpath(os.path.abspath(d.strip()))) if d and d.strip() else ""

    def _remember_dir_mode(self):
        """改了保存方式：记到当前目录上（以后切回这个目录就用它）。"""
        k = self._dir_key(self.dir_var.get())
        if k:
            self.dir_modes[k] = self._folder_mode()
        self._build_fav_chips()
        self._save_settings()

    def _follow_dir_mode(self):
        """切换了目录：这个目录记过保存方式就换成它；没记过的目录沿用当前方式，并记下来。"""
        k = self._dir_key(self.dir_var.get())
        if not k:
            return
        m = self.dir_modes.get(k)
        if m and m != self._folder_mode():
            self.folder_mode_var.set(FOLDER_MODES[m][0])
            self.status_var.set(f"保存方式已切换为这个目录记住的「{FOLDER_MODES[m][0]}」")
        elif not m:
            self.dir_modes[k] = self._folder_mode()
        if hasattr(self, "fav_row"):
            self._build_fav_chips()

    def _save_dir_now(self, *_):
        """保存目录一改就记住（下次打开程序就是它），不用等到点「开始下载」。"""
        self._follow_dir_mode()
        d = self.dir_var.get().strip()
        if d and d != self.settings.get("download_dir"):
            self._save_settings()
            self.status_var.set(f"默认保存目录已设为：{d}")

    def _reset_dir(self):
        self.dir_var.set(default_root())
        self._save_dir_now()

    # ---------------------------------------------------------------- 常用下载目录
    FAV_MAX = 12

    @staticmethod
    def _same_dir(a, b):
        n = lambda p: os.path.normcase(os.path.normpath(os.path.abspath(p.strip()))) if p and p.strip() else ""
        return n(a) == n(b)

    def _is_fav(self, d):
        return any(self._same_dir(d, x) for x in self.fav_dirs)

    def _fill_dir_box(self):
        vals = list(self.fav_dirs)
        if not any(self._same_dir(default_root(), x) for x in vals):
            vals.append(default_root())
        self.dir_box.configure(values=vals)

    def _use_dir(self, d):
        """切换到某个常用目录：检查能否写入，然后立刻记住。"""
        if self.running:
            return
        d = os.path.normpath(d.strip())
        if not dir_usable(d):
            messagebox.showwarning("提示", f"「{d}」现在无法写入（可能没有这个盘、网络盘没连上或没有权限），"
                                         "请换一个目录。")
            self.dir_var.set(self.settings.get("download_dir") or default_root())
            return
        self.dir_var.set(d)
        self._save_dir_now()

    def _toggle_fav(self):
        if self.running:
            return
        d = self.dir_var.get().strip()
        if not d:
            return
        if self._is_fav(d):
            self.fav_dirs = [x for x in self.fav_dirs if not self._same_dir(d, x)]
            self.status_var.set(f"已从常用目录中移除：{d}")
        else:
            if not dir_usable(d):
                messagebox.showwarning("提示", f"「{d}」无法写入，不能加入常用目录。")
                return
            if len(self.fav_dirs) >= self.FAV_MAX:
                messagebox.showwarning("提示", f"常用目录最多 {self.FAV_MAX} 个，请先在「管理常用…」里删掉一些。")
                return
            self.fav_dirs.append(os.path.normpath(d))
            self.status_var.set(f"已加入常用目录：{d}")
        self._build_fav_chips()
        self._save_settings()

    def _fav_label(self, d):
        name = os.path.basename(os.path.normpath(d)) or d
        drive = os.path.splitdrive(os.path.abspath(d))[0]
        names = [os.path.basename(os.path.normpath(x)) for x in self.fav_dirs]
        if names.count(name) > 1:          # 同名文件夹：带上上一级目录区分
            name = os.path.join(os.path.basename(os.path.dirname(os.path.normpath(d))), name)
        return f"{drive} {name}".strip() if drive else name

    def _build_fav_chips(self):
        for w in self.fav_chips:
            w.destroy()
        self.fav_chips = []
        if not self.fav_dirs:
            w = ttk.Label(self.fav_row, text="还没有常用目录：选好「保存到」后点「☆ 加入常用」，以后一点就能切换",
                          style="Hint.TLabel")
            self.fav_chips.append(w)
        for d in self.fav_dirs:
            m = self.dir_modes.get(self._dir_key(d))
            b = ttk.Button(self.fav_row, text=self._fav_label(d) + (f" · {FOLDER_SHORT[m]}" if m else ""),
                           style="Chip.TButton",
                           command=lambda d=d: self._use_dir(d))
            b.bind("<Enter>", lambda e, d=d: self.status_var.set(f"常用目录：{d}"))
            if self.running:
                b.state(["disabled"])
            self.fav_chips.append(b)
        self._update_fav_btn()
        self._flow_fav_chips()

    def _flow_fav_chips(self, _e=None):
        """常用目录按钮按可用宽度自动换行（目录多、名字长时不会超出窗口）。
        用 place 按坐标逐个摆放：grid 会让不同行的按钮按列对齐，反而把按钮挤出窗口。"""
        self.fav_row.update_idletasks()
        avail = self.fav_row.winfo_width()
        if avail <= 1:
            avail = self.root.winfo_width() - self.px(200)
        gap, vgap = self.px(6), self.px(4)
        x = y = row_h = 0
        for w in self.fav_chips:
            need_w, need_h = w.winfo_reqwidth(), w.winfo_reqheight()
            if x and x + need_w > avail:
                x, y, row_h = 0, y + row_h + vgap, 0
            w.place(x=x, y=y)
            x += need_w + gap
            row_h = max(row_h, need_h)
        h = y + row_h
        if h and int(self.fav_row.cget("height") or 0) != h:
            self.fav_row.configure(height=h)

    def _update_fav_btn(self):
        if not hasattr(self, "fav_btn"):
            return
        fav = self._is_fav(self.dir_var.get())
        self.fav_btn.configure(text="★ 已常用" if fav else "☆ 加入常用")
        cur = self.dir_var.get()
        for b, d in zip([w for w in self.fav_chips if isinstance(w, ttk.Button)], self.fav_dirs):
            b.configure(style="ChipOn.TButton" if self._same_dir(cur, d) else "Chip.TButton")

    def _edit_favs(self):
        if self.running:
            return
        dlg = tk.Toplevel(self.root)
        dlg.configure(bg=C["card"])
        dlg.title("管理常用下载目录")
        dlg.transient(self.root)
        dlg.grab_set()
        frm = ttk.Frame(dlg, padding=16)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="常用下载目录", style="Title.TLabel").pack(anchor="w")
        ttk.Label(frm, text=f"每行一个文件夹路径（最多 {self.FAV_MAX} 个），顺序就是按钮的顺序；可以是网络盘，如 \\\\服务器\\共享\\数据").pack(
            anchor="w", pady=(4, 0))
        txt = tk.Text(frm, width=70, height=10, font=self.F(10), relief="flat", borderwidth=0,
                      highlightthickness=1, highlightbackground=C["line"], highlightcolor=C["accent"],
                      padx=8, pady=6, selectbackground=C["select"], wrap="none")
        txt.pack(fill="both", expand=True, pady=(6, 8))
        txt.insert("1.0", "\n".join(self.fav_dirs))
        txt.focus_set()
        bar = ttk.Frame(frm)
        bar.pack(fill="x")

        def add_dir():
            d = filedialog.askdirectory(parent=dlg, title="选择要加入的常用目录",
                                        initialdir=self.dir_var.get().strip() or os.path.expanduser("~"))
            if d:
                cur = txt.get("1.0", "end").strip()
                txt.insert("end", ("\n" if cur else "") + os.path.normpath(d))

        def save():
            out, bad = [], []
            for line in txt.get("1.0", "end").splitlines():
                d = line.strip().strip('"')
                if not d or any(self._same_dir(d, x) for x in out):
                    continue
                d = os.path.normpath(d)
                (out if dir_usable(d) else bad).append(d)
            if bad and not messagebox.askyesno(
                    "确认", "下面这些目录现在无法写入（可能没有这个盘或网络盘没连上）：\n\n" + "\n".join(bad)
                    + "\n\n仍然保留它们吗？（选「否」则删掉）", parent=dlg):
                bad = []
            out = (out + bad)[:self.FAV_MAX]
            self.fav_dirs = out
            self._build_fav_chips()
            self._save_settings()
            self.status_var.set(f"常用目录已保存，共 {len(out)} 个")
            dlg.destroy()

        ttk.Button(bar, text="添加文件夹…", command=add_dir).pack(side="left")
        ttk.Button(bar, text="加入当前「保存到」", command=lambda: txt.insert(
            "end", ("\n" if txt.get("1.0", "end").strip() else "") + self.dir_var.get().strip())).pack(
            side="left", padx=(6, 0))
        ttk.Button(bar, text="取消", command=dlg.destroy).pack(side="right")
        ttk.Button(bar, text="保存", style="Accent.TButton", command=save).pack(side="right", padx=(0, 8))
        dlg.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dlg.winfo_height()) // 3
        dlg.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    def _check_dir_on_start(self):
        """启动时检查保存目录：第一次使用时请用户确认 / 选择；目录所在的盘在这台电脑上不存在时提示重新选择。"""
        if self.exit_when_done or self.tasks:
            return                                         # 定时 / 命令行自动运行：不弹窗
        d = self.dir_var.get().strip()
        if not self.settings.get("download_dir"):
            if messagebox.askyesno("设置默认保存目录",
                                   f"下载的文件默认保存到：\n\n{d}\n\n是否要换一个位置？\n"
                                   "（以后也可以在「账号与设置 → 保存到」里随时修改）"):
                self._browse_dir()
            self.settings["download_dir"] = self.dir_var.get().strip()
            self._save_settings()
        elif not dir_usable(d):
            fb = default_root()
            if messagebox.askyesno("保存目录不可用",
                                   f"上次设置的保存目录「{d}」在这台电脑上不可用（可能没有这个盘）。\n\n"
                                   "现在重新选择一个吗？\n（选「否」则使用默认位置：" + fb + "）"):
                if self._browse_dir():
                    return
            self.dir_var.set(fb)
            self._save_dir_now()

    def _open_dir(self):
        """打开下载目录：在「数据下载」页时打开当前功能页签的文件夹（如 …\\猪只转移），
        这个功能还没下载过（文件夹还没建）就打开下载主目录。"""
        root = self.dir_var.get().strip()
        if not root or not os.path.isdir(root):
            messagebox.showinfo("提示", "下载目录还不存在，开始下载后会自动创建。")
            return
        d, name = root, ""
        try:
            on_download = self.main_nb.index(self.main_nb.select()) == 0
            i = self.nb.index_current()
        except (tk.TclError, AttributeError):
            on_download, i = False, None
        if on_download and i is not None and 0 <= i < len(KIND_ORDER):
            kind = KIND_ORDER[i]
            name = KINDS[kind][0]
            sub = self._kind_dir(root, kind)
            if os.path.isdir(sub):
                d = sub
        _open_path(d)
        if name and d == root and self._folder_mode() != "flat":
            self.status_var.set(f"「{name}」还没有下载过，已打开下载主目录")
        else:
            self.status_var.set(f"已打开：{d}")

    # ================================================================ 运行
    def _set_running(self, flag):
        self.running = flag
        for w in self.lock_widgets:
            try:
                w.state(["disabled"] if flag else ["!disabled"])
            except Exception:
                pass
        self.start_btn.state(["disabled"] if flag else ["!disabled"])
        self.stop_btn.state(["!disabled"] if flag else ["disabled"])
        self._update_quarter_buttons()
        self._update_t_quarters()
        self._g_mode_changed()
        for w in self.fav_chips:
            if isinstance(w, ttk.Button):
                w.state(["disabled"] if flag else ["!disabled"])
        try:
            self.g_text.configure(state="disabled" if flag else "normal")
            self.e_text.configure(state="disabled" if flag else "normal")
            self.p_text.configure(state="disabled" if flag else "normal")
        except tk.TclError:
            pass

    @staticmethod
    def _payload(t):
        if t["kind"] == "report":
            return rp.make_group(t["field"], t["start"], t["end"], t.get("org", ""))
        if t["kind"] == "transfer":
            return tr.make_group(t["farm"], t["start"], t["end"], t.get("out", ""), t.get("inn", ""))
        if t["kind"] == "genetic":
            return gn.make_task(t["farm"], t["start"], t["end"], list(t["codes"]), t["trait"])
        if t["kind"] == "ebv":
            return ev.make_task(list(t["codes"]))
        if t["kind"] == "pedigree":
            return pd.make_task(list(t["codes"]), list(t["farms"]), t["status"])
        if t["kind"] == "gilt":
            return cg.make_task(t["start"], t["end"], t["sow"], t["src"], t["src_type"], t["trait"],
                                t["growth"], t["ebv"], fmt=t.get("fmt") or gilt_fmt(), dest=t.get("dest") or "转入场",
                                keep_raw=t.get("keep_raw", True))
        return {"farm": t["farm"], "stage": t["stage"]}

    def _start(self, only=None, auto=False):
        """only：只运行这些任务（定时下载用）；auto：定时触发，出问题只记日志、不弹窗。"""
        if self.running:
            return False

        def warn(msg):
            if auto:
                self._append_log("定时下载未能开始：" + msg)
            else:
                messagebox.showwarning("提示", msg)

        if only is not None:
            run = list(only)
        else:
            if not self.tasks:
                warn("请先在上方选好条件，点「添加到任务列表」")
                return False
            run = [t for t in self.tasks if t["state"] not in ("ok", "empty", "skip")]
            if not run:
                if not messagebox.askyesno("提示", "列表中的任务都已完成，是否全部重新运行？"):
                    return False
                run = list(self.tasks)
        if not run:
            warn("没有要运行的任务")
            return False
        # 不同场用不同账号：按账号分批，每批用那个账号的密码（当前账号用输入框里的，其他用保存的）
        groups = group_accounts(run, self._current_account())
        batches_acct = [(acct, self._password_for(acct)) for acct, _ in groups]
        if len(groups) == 1:
            user, pwd = batches_acct[0]
            if not user or not pwd:
                warn("请填写账号和密码（或检查程序目录的 .env）")
                if not auto:
                    self.pwd_entry.focus_set()
                return False
        else:
            missing = [a for a, p in batches_acct if not p]
            if missing:
                msg = "、".join(f"「{a or '（未填）'}」" for a in missing)
                if auto:
                    self._append_log(f"定时下载：账号 {msg} 没有保存密码，它们的任务会标为失败，其他账号照常下载")
                elif not messagebox.askyesno(
                        "有账号没有密码",
                        f"账号 {msg} 没有保存密码，它们的任务会标为失败。\n"
                        "要先去「设置 › 账号」填好密码并「保存账号」吗？\n\n"
                        "选「是」= 先不下载；选「否」= 其他账号照常下载。"):
                    pass
                else:
                    return False
        run = [t for _, ts in groups for t in ts]
        root_dir = os.path.abspath(self.dir_var.get().strip() or default_root())
        if not dir_usable(root_dir):
            if auto:
                fb = default_root()
                if not dir_usable(fb):
                    warn(f"保存目录「{root_dir}」不可用，默认目录「{fb}」也不可用")
                    return False
                self._append_log(f"保存目录「{root_dir}」不可用（这台电脑可能没有该盘），本次改存到「{fb}」")
                root_dir = fb
            else:
                messagebox.showwarning("保存目录不可用",
                                       f"无法在「{root_dir}」保存文件（这台电脑可能没有这个盘，或没有写入权限）。\n"
                                       "请重新选择保存目录。")
                if not self._browse_dir():
                    return False
                root_dir = os.path.abspath(self.dir_var.get().strip())
        self.auto_run = auto
        self.dir_var.set(root_dir)
        self._save_settings()

        # 先按账号分批；每批里同一功能的任务排在一起连续执行（减少来回切换页面），功能顺序按首次出现的顺序
        batches, ordered, offset = [], [], 0
        for (acct, items_), (_a, pwd_) in zip(groups, batches_acct):
            order = list(dict.fromkeys(t["kind"] for t in items_))
            segs = []
            for kind in order:
                items = [t for t in items_ if t["kind"] == kind]
                segs.append((kind, [self._payload(t) for t in items], offset))
                ordered += items
                offset += len(items)
                # 只给本次要运行的功能指定目录；文件夹等真正保存文件时才创建，不再预先建好所有功能的文件夹
                KINDS[kind][1].CONFIG["DOWNLOAD_DIR"] = self._kind_dir(root_dir, kind)
                if kind == "gilt":              # 组合任务里还要用到这几个功能，各自存到自己的文件夹
                    for k in ("transfer", "genetic", "ebv"):
                        KINDS[k][1].CONFIG["DOWNLOAD_DIR"] = self._kind_dir(root_dir, k)
            batches.append((acct, pwd_, segs))
        run = ordered

        core.CONFIG["KEEP_LOGIN"] = bool(self.keep_login_var.get())
        core.CONFIG["API_MODE"] = bool(self.api_var.get())
        for mod in (tr, rp):                    # 这两个功能有自己的默认值，跟随界面开关
            maps = getattr(mod.CONFIG, "maps", None)
            if maps and maps[0] is not core.CONFIG:
                maps[0]["API_MODE"] = bool(self.api_var.get())
        self._apply_folder_config()
        core.HEADLESS = bool(self.headless_var.get())
        core.STOP_EVENT = threading.Event()
        core.PROGRESS_HOOK = lambda n, total, unit="条": self.msg_q.put(("progress", n, total, unit))
        tr.CONFIG["MANUAL_PARAMS"] = False

        for t in run:
            t.update(state="wait", path="", count="", elapsed="", note="", n=None)
            self._render(t)
        self.run_list = run
        self.done_count = 0
        self.progress.configure(maximum=len(run), value=0)
        self.pct_var.set("0%")
        self.run_t0 = time.time()
        self.cur_task = None
        self.stop_requested = False
        # 下载后整理用到的设置在主线程先算好；出错只关掉整理，不能让下载卡住
        try:
            self.after_snapshot = {k: v.get() for k, v in getattr(self, "after_vars", {}).items()}
            root_dir = self.dir_var.get().strip() or default_root()
            self.after_dirs = {k: self._kind_dir(root_dir, k) for k in AFTER_KINDS}
        except Exception as e:
            self.after_snapshot, self.after_dirs = {}, {}
            self._append_log(f"警告：下载后整理的设置有误，本次不整理（{type(e).__name__}: {e}）")
        self._set_running(True)
        self._append_log(f"开始下载 {len(run)} 个任务（{'后台运行' if core.HEADLESS else '显示浏览器'}）"
                         + (f"，分 {len(batches)} 批：" + " → ".join(f"{a}（{sum(len(p) for _, p, _ in sg)} 个）"
                                                                   for a, _, sg in batches)
                            if len(batches) > 1 else ""))
        self.batch_bounds = [(a, sum(len(p) for _, p, _ in sg)) for a, _, sg in batches]
        try:
            self.worker = threading.Thread(target=self._work, args=(batches,), daemon=True)
            self.worker.start()
        except Exception as e:                      # 启动不了也要回到可操作状态，不能一直显示「正在启动」
            self._append_log(f"启动下载失败：{type(e).__name__}: {e}")
            self._set_running(False)
            return False
        return True

    def _password_for(self, acct):
        """账号的密码：当前账号用输入框里的；其他账号用保存的（解不开 / 没保存为空）。"""
        acct = (acct or "").strip()
        if acct and acct == self._current_account() and self.pwd_var.get().strip():
            return self.pwd_var.get().strip()
        a = self._account(acct)
        try:
            return core.decrypt_password(a.get("pwd") or "") if a else ""
        except Exception:
            return ""

    def _work(self, batches):
        segments = [sg for _, _, segs in batches for sg in segs]
        def hook(line):
            self.msg_q.put(("log", re.sub(r"^\[\d{2}:\d{2}:\d{2}\]\s*", "", line)))

        core.LOG_HOOK = hook
        n_ok = 0
        total = sum(len(p) for _, p, _ in segments)
        index = [kind for kind, payloads, _ in segments for _p in payloads]       # 全局序号 → 功能
        after = {k for k in AFTER_KINDS if getattr(self, "after_snapshot", {}).get(k)}
        got = []

        def status(i, n, st, info=None):
            self.msg_q.put(("status", i, st, info))
            if st == "ok" and 1 <= i <= len(index) and index[i - 1] in after and index[i - 1] not in got:
                got.append(index[i - 1])
        try:
            # 所有功能共用一个浏览器：一个功能做完只回首页，再进入下一个功能，不重启浏览器、不重新登录
            res = core.run_accounts([(u, p, [(KINDS[kind][1].ADAPTER, payloads) for kind, payloads, _ in segs])
                                     for u, p, segs in batches], status_fn=status)
            n_ok = len(res)
            if got and not (core.STOP_EVENT is not None and core.STOP_EVENT.is_set()):
                self.msg_q.put(("note", "正在整理下载的数据 …"))
                try:
                    import app_fpf
                    alerts = []
                    for kind in got:
                        if kind in self.after_dirs:
                            app_fpf.after_download(kind, self.after_dirs[kind], core.log, alerts)
                    if alerts:
                        self.msg_q.put(("schema_alert", alerts))
                except Exception as e:
                    core.log(f"下载后整理失败（下载的文件不受影响）：{type(e).__name__}: {e}")
            self.msg_q.put(("done", n_ok, total))
        except core.StopRequested:
            self.msg_q.put(("done", n_ok, total))
        except core.LoginFatal as e:
            self.msg_q.put(("error", str(e), False))
        except SystemExit as e:
            self.msg_q.put(("error", str(e), False))
        except BaseException as e:
            self.msg_q.put(("error", f"{type(e).__name__}: {e}\n{traceback.format_exc()}", True))
        finally:
            core.LOG_HOOK = None
            core.PROGRESS_HOOK = None

    def _stop(self):
        if self.running and core.STOP_EVENT is not None:
            core.STOP_EVENT.set()
            self.stop_requested = True
            self.stop_btn.state(["disabled"])
            self.status_var.set("正在停止…")
            self._append_log("收到停止指令，当前步骤结束后退出（猪只转移已导出的单据下次会自动跳过）")
            self.root.after(10000, self._force_stop_if_needed)

    def _force_stop_if_needed(self):
        if self.running and self.worker and self.worker.is_alive():
            self._append_log("停止超时，强制关闭浏览器")
            threading.Thread(target=core.force_quit, daemon=True).start()

    def _finish_running(self):
        for t in self.run_list:
            if t["state"] in ("wait", "start"):
                t["state"] = "cancel" if t["state"] == "wait" else "stopped"
                self._render(t)
        self._set_running(False)
        self.cur_task = None
        core.STOP_EVENT = None
        self._refresh_count()

    def _tick(self):
        now = time.time()
        if not self.running or now - self._last_tick < 1:
            return
        self._last_tick = now
        if getattr(self, "combo_running", False):
            self._combo_tick(now)
            return
        if not self.stop_requested:
            total = len(self.run_list)
            if self.cur_task is None and self.done_count == 0:
                head = "正在启动浏览器并登录…"
            else:
                idx = self.run_list.index(self.cur_task) + 1 if self.cur_task in self.run_list else self.done_count
                head = f"正在下载第 {max(idx, 1)}/{total} 个任务"
                if self.cur_task is not None:
                    head += f"（{KINDS[self.cur_task['kind']][0]}）"
            bounds = getattr(self, "batch_bounds", [])
            if len(bounds) > 1:                     # 按账号分批时：第几批、哪个账号
                idx = self.run_list.index(self.cur_task) + 1 if self.cur_task in self.run_list else self.done_count + 1
                end = 0
                for bi, (acct, n) in enumerate(bounds, 1):
                    end += n
                    if idx <= end:
                        head += f" · 第 {bi}/{len(bounds)} 批（{acct}）"
                        break
            self.status_var.set(f"{head} · 已用时 {core.fmt_secs(now - self.run_t0)}")
        if self.cur_task is not None and self.cur_t0:
            self.cur_task["elapsed"] = core.fmt_secs(now - self.cur_t0)
            self._render(self.cur_task)

    def _pump(self):
        try:
            while True:
                kind, *payload = self.msg_q.get_nowait()
                if kind == "log":
                    self._append_log(payload[0])
                elif kind == "status":
                    self._on_status(*payload)
                elif kind == "note":
                    self.status_var.set(payload[0])
                elif kind == "schema_alert":
                    self._schema_alert(payload[0])
                elif kind == "progress":
                    n, total, unit = payload
                    if self.cur_task is not None:
                        if unit == "段":
                            self.cur_task["note"] = f"超过 5 万条，分段下载中：已完成 {n}/{total} 段"
                        elif unit == "批":
                            self.cur_task["note"] = f"国标编码分批下载中：已完成 {n}/{total} 批"
                        elif unit == "轮":
                            self.cur_task["note"] = f"按场 / 在场状态循环查询：已完成 {n}/{total} 轮"
                        else:
                            self.cur_task["count"] = f"{n}/{total}" if total else str(n)
                            self.cur_task["note"] = f"进行中：第 {n}/{total or '?'} {unit}"
                        self._render(self.cur_task)
                elif kind == "done":
                    self._on_done(*payload)
                elif kind.startswith("c") and kind in ("clog", "cstatus", "cstep", "cprogress", "cdone", "cerror"):
                    self._combo_msg(kind, payload)
                elif kind == "error":
                    text, detail = payload
                    self._finish_running()
                    self.status_var.set("出错")
                    self._append_log("发生错误：" + text)
                    if self.auto_run:
                        self._after_auto_run()
                    else:
                        messagebox.showerror("错误", text if not detail else text.splitlines()[0])
        except queue.Empty:
            pass
        self._tick()
        self._check_schedule()
        self.root.after(100, self._pump)

    def _on_status(self, i, state, info):
        if not 1 <= i <= len(self.run_list):
            return
        t = self.run_list[i - 1]
        if state == "start":
            self.cur_task, self.cur_t0 = t, time.time()
            t["note"] = "进行中…"
        else:
            if self.cur_t0 and self.cur_task is t:
                t["elapsed"] = core.fmt_secs(time.time() - self.cur_t0)
            if state == "ok":
                t["path"], cnt, t["n"] = _result_info(info)
                t["count"] = cnt or t["count"]
                t["note"] = ""
            elif state == "empty":
                t["count"], t["note"], t["n"] = "0", "无数据", 0
            elif state == "fail":
                t["note"] = (info or "")[:100]
            if state in ("ok", "empty", "fail"):
                self.done_count += 1
                self.progress.configure(value=self.done_count)
                self.pct_var.set(f"{self.done_count * 100 // max(len(self.run_list), 1)}%")
            if self.cur_task is t:
                self.cur_task = None
        t["state"] = state
        self._render(t)
        self._refresh_count()

    def _on_done(self, n_ok, total):
        stopped = self.stop_requested
        empty = sum(1 for t in self.run_list if t["state"] == "empty")
        fail = sum(1 for t in self.run_list if t["state"] == "fail")
        self._finish_running()
        dur = core.fmt_secs(time.time() - self.run_t0) if self.run_t0 else ""
        if stopped:
            self.status_var.set(f"已停止：完成 {n_ok + empty}/{total} 个任务")
            self._append_log("已停止下载")
            return
        summary = f"完成 {n_ok}/{total} 个任务" + (f"，无数据 {empty} 个" if empty else "") \
            + (f"，失败 {fail} 个" if fail else "")
        self.status_var.set(f"{summary}，用时 {dur}")
        self._append_log(f"全部结束：{summary}，用时 {dur}")
        if self.auto_run:
            if not self._run_pending_combo():
                self._after_auto_run()
            return
        msg = f"下载结束：{summary}，用时 {dur}。"
        if fail:
            msg += "\n再点「开始下载」会只重试未完成的任务。"
        if messagebox.askyesno("下载完成", msg + "\n\n是否打开下载目录？"):
            _open_path(self.dir_var.get().strip())

    # ================================================================ 定时下载
    def _after_auto_run(self):
        self.auto_run = False
        self._show_next_run()
        if self.exit_when_done:
            self._append_log("定时下载完成，程序自动退出")
            self.root.after(2000, self._on_close)

    def _show_next_run(self):
        nxt = sp.next_run(self.sched)
        if self.sched["mode"] == "off" or not self.sched["templates"] or not nxt:
            text = ""
        elif self.sched["mode"] == "windows":
            text = f"下次定时下载  {nxt:%m-%d %H:%M}  ·  Windows 计划任务"
        else:
            text = f"下次定时下载  {nxt:%m-%d %H:%M}  ·  需保持程序开着"
        if hasattr(self, "sched_desc"):
            self.sched_desc.set((sp.describe(self.sched) + (f"\n{text}" if text else ""))
                                if self.sched["mode"] != "off" and self.sched["templates"] else "没有设置定时下载")
        if text != self.sched_var.get():
            self.sched_var.set(text)
            if text:
                self.sched_chip.grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))
            else:
                self.sched_chip.grid_remove()

    def _check_schedule(self):
        now = time.time()
        if now - self._last_sched_check < 15:
            return
        self._last_sched_check = now
        self._show_next_run()
        if not self.running and sp.is_due(self.sched):
            self._append_log(f"到达定时时间（{sp.describe(self.sched)}），开始定时下载")
            self._run_schedule(auto=True)

    def _run_schedule(self, auto=True):
        """按计划把任务模板展开成本次的任务（日期按规则现算），只运行这些任务。"""
        if not self.sched["templates"]:
            if not auto:
                messagebox.showwarning("提示", "定时计划里还没有任务模板")
            return False
        acct = (self.sched.get("account") or "").strip()
        if acct and acct != self.user_var.get().strip():
            if self._pick_account(acct):
                self._append_log(f"定时下载：使用账号「{acct}」")
            else:
                self._append_log(f"定时下载：账号「{acct}」没有保存密码，改用当前账号「{self.user_var.get().strip()}」")
        self.sched["last_run"] = clock.now().isoformat(timespec="seconds")
        self._save_settings()
        a, b = sp.date_range(self.sched["rule"])
        self._append_log(f"定时下载：日期范围「{self.sched['rule']}」= {a} ~ {b}")
        objs, combo_objs = [], []
        self._apply_refresh_months()
        n_skip = 0
        for kind, params in sp.expand(self.sched["templates"], self.sched["rule"]):
            if kind == "report":
                a_, b_ = datetime.date.fromisoformat(params["start"]), datetime.date.fromisoformat(params["end"])
                if self._add_report_task(params["org"], params["field"], a_, b_,
                                         account=params.get("account")) == "skip":
                    n_skip += 1
                    continue
                desc = f"{params['org']} · {params['field']}  " + \
                    (f"{a_:%Y年%m月}" if sp.is_full_month(a_, b_) else f"{a_} ~ {b_}")
            elif kind == "transfer":
                if self._add_transfer_task(params["farm"], datetime.date.fromisoformat(params["start"]),
                                           datetime.date.fromisoformat(params["end"]),
                                           account=params.get("account"), out=params.get("out", ""),
                                           inn=params.get("inn", "")) == "skip":
                    n_skip += 1
                    continue
                tag = tr.inout_tag(params["farm"], params.get("out", ""), params.get("inn", ""))
                desc = f"{params['farm']}{' · ' + tag if tag else ''}  {params['start']} ~ {params['end']}"
            elif kind == "genetic":
                desc = gn.task_name(gn.make_task(params["farm"], params["start"], params["end"],
                                                 params["codes"], params["trait"]))
            elif kind == "ebv":
                desc = ev.task_name(ev.make_task(list(params["codes"])))
            elif kind == "pedigree":
                desc = pd.task_name(pd.make_task(list(params["codes"]), list(params["farms"]), params["status"]))
            elif kind == "gilt":                 # 组合任务：放到「组合任务」页，下载任务跑完后接着在那里运行
                t, _ = self._add_gilt_task(params["start"], params["end"], list(params["sow"]), params["src_type"],
                                           params["trait"], params["growth"], params["ebv"],
                                           account=params.get("account"), fmt=params.get("fmt"),
                                           keep_raw=params.get("keep_raw", True))
                if t not in combo_objs:
                    combo_objs.append(t)
                continue
            else:
                desc = f"{params['farm']} · {params['stage']}"
            params = dict(params)
            acct_ = params.pop("account", None)
            t, _ = self._add(kind, desc, account=acct_, **params)
            if t not in objs:
                objs.append(t)
        self._refresh_count()
        if n_skip:
            self._append_log(f"定时下载：{n_skip} 个整月以前已下载，跳过")
        self._pending_combo = (combo_objs, auto) if combo_objs and objs else None
        if not objs:
            if combo_objs:
                return self._start_combo(only=combo_objs, auto=auto)
            self._append_log("定时下载：没有需要下载的任务")
            return False
        return self._start(only=objs, auto=auto)

    def _run_pending_combo(self):
        """定时下载里有组合任务：下载任务跑完后，接着在「组合任务」页运行。返回是否已开始。"""
        pend, self._pending_combo = getattr(self, "_pending_combo", None), None
        if not pend:
            return False
        self._append_log("接着运行定时下载里的组合任务（在「组合任务」页）")
        return self._start_combo(only=pend[0], auto=pend[1])

    def _templates_from_list(self):
        """把当前任务列表变成任务模板（去掉日期，同样的场 / 字段只留一个）。"""
        out = []
        for t in self.tasks + getattr(self, "combo_tasks", []):
            if t["kind"] == "report":
                tp = {"kind": "report", "org": t.get("org", ""), "field": t["field"]}
            elif t["kind"] == "transfer":
                tp = {"kind": "transfer", "farm": t["farm"], "split": bool(self.split_var.get()),
                      **{k: t[k] for k in ("out", "inn") if t.get(k)}}
            elif t["kind"] == "genetic":
                tp = {"kind": "genetic", "trait": t["trait"], "farm": t["farm"], "codes": list(t["codes"]),
                      "dated": bool(t["start"]), "split": bool(self.g_split.get())}
            elif t["kind"] == "ebv":
                tp = {"kind": "ebv", "codes": list(t["codes"])}
            elif t["kind"] == "pedigree":
                tp = {"kind": "pedigree", "codes": list(t["codes"]), "farms": list(t["farms"]), "status": t["status"]}
            elif t["kind"] == "gilt":                # 来源场不记具体场：定时运行时按类型从场列表里取
                tp = {"kind": "gilt", "sow": list(t["sow"]), "src_type": t["src_type"], "trait": t["trait"],
                      "growth": t["growth"], "ebv": t["ebv"], "fmt": t.get("fmt") or gilt_fmt(),
                      "keep_raw": t.get("keep_raw", True)}
            else:
                tp = {"kind": "sow", "farm": t["farm"], "stage": t["stage"]}
            tp["account"] = t.get("account") or ""           # 模板记住任务的账号，定时运行时按账号分批
            if tp not in out:
                out.append(tp)
        return out

    def _edit_schedule(self):
        if self.running:
            return
        sc = dict(self.sched)
        sc["templates"] = list(sc["templates"])
        dlg = tk.Toplevel(self.root)
        dlg.configure(bg=C["card"])
        dlg.title("定时下载")
        dlg.transient(self.root)
        dlg.grab_set()
        frm = ttk.Frame(dlg, padding=16)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)
        lp = {"sticky": "w", "padx": (0, 10), "pady": 4}

        ttk.Label(frm, text="运行方式").grid(row=0, column=0, **lp)
        mode = tk.StringVar(value=sc["mode"])
        row = ttk.Frame(frm)
        row.grid(row=0, column=1, sticky="w")
        for k, txt in sp.MODES.items():
            ttk.Radiobutton(row, text=txt, value=k, variable=mode).pack(anchor="w")

        ttk.Label(frm, text="时间").grid(row=1, column=0, **lp)
        row = ttk.Frame(frm)
        row.grid(row=1, column=1, sticky="w")
        freq = tk.StringVar(value=sp.FREQS[sc["freq"]])
        wd = tk.StringVar(value=sp.WEEKDAYS[sc["weekday"]])
        md = tk.StringVar(value=str(sc["monthday"]))
        tm = tk.StringVar(value=sc["time"])
        ttk.Combobox(row, textvariable=freq, values=list(sp.FREQS.values()), state="readonly", width=6).pack(side="left")
        cb_wd = ttk.Combobox(row, textvariable=wd, values=sp.WEEKDAYS, state="readonly", width=5)
        sp_md = ttk.Spinbox(row, from_=1, to=28, width=4, textvariable=md, justify="center")
        lb_md = ttk.Label(row, text="日")
        lb_tm = ttk.Label(row, text="时刻")
        e_tm = ttk.Entry(row, textvariable=tm, width=7, justify="center")

        def relayout(*_):
            for w in (cb_wd, sp_md, lb_md, lb_tm, e_tm):
                w.pack_forget()
            f = next(k for k, v in sp.FREQS.items() if v == freq.get())
            if f == "weekly":
                cb_wd.pack(side="left", padx=(6, 0))
            elif f == "monthly":
                sp_md.pack(side="left", padx=(6, 0))
                lb_md.pack(side="left", padx=(2, 0))
            lb_tm.pack(side="left", padx=(14, 4))
            e_tm.pack(side="left")
        freq.trace_add("write", relayout)
        relayout()
        ttk.Label(frm, text="时刻格式 HH:MM，如 07:30；每月只能选 1–28 日", style="Hint.TLabel").grid(
            row=2, column=1, sticky="w")

        ttk.Label(frm, text="日期范围").grid(row=3, column=0, **lp)
        rule = tk.StringVar(value=sc["rule"])
        row = ttk.Frame(frm)
        row.grid(row=3, column=1, sticky="w")
        ttk.Combobox(row, textvariable=rule, values=sp.RULES, state="readonly", width=18).pack(side="left")
        rng_lbl = ttk.Label(row, text="", style="Hint.TLabel")
        rng_lbl.pack(side="left", padx=(10, 0))

        def show_rng(*_):
            a, b = sp.date_range(rule.get())
            rng_lbl.configure(text=f"今天运行的话 = {a} ~ {b}（母猪档案、育种值、不限日期的遗传性状不按日期）")
        rule.trace_add("write", show_rng)
        show_rng()

        ttk.Label(frm, text="任务模板").grid(row=4, column=0, sticky="nw", padx=(0, 10), pady=4)
        box = ttk.Frame(frm)
        box.grid(row=4, column=1, sticky="nsew", pady=4)
        box.columnconfigure(0, weight=1)
        frm.rowconfigure(4, weight=1)
        lst = tk.Listbox(box, height=8, font=self.F(9), activestyle="none", selectmode="extended",
                         relief="flat", borderwidth=0, highlightthickness=1, highlightbackground=C["line"],
                         highlightcolor=C["accent"], selectbackground=C["select"], selectforeground=C["text"],
                         background=C["field"], foreground=C["text"])
        lst.grid(row=0, column=0, sticky="nsew")

        def fill():
            lst.delete(0, "end")
            for t in sc["templates"]:
                lst.insert("end", sp.template_desc(t))
        fill()
        bar = ttk.Frame(box)
        bar.grid(row=1, column=0, sticky="ew", pady=(4, 0))

        def from_list():
            tps = self._templates_from_list()
            if not tps:
                messagebox.showwarning("提示", "任务列表是空的：先在主界面添加任务（日期随便选），再点这里", parent=dlg)
                return
            sc["templates"] = tps
            fill()

        def remove():
            for i in sorted(lst.curselection(), reverse=True):
                del sc["templates"][i]
            fill()
        ttk.Button(bar, text="用当前任务列表生成", command=from_list).pack(side="left")
        ttk.Button(bar, text="删除选中", command=remove).pack(side="left", padx=6)
        ttk.Label(frm, text="任务模板只记录「功能 + 公司/场 + 字段/阶段」，不记日期；\n每次运行时按上面的日期范围现算。"
                           "先在主界面把要定时下载的任务加到列表（日期随便选），再点「用当前任务列表生成」。"
                           "\n使用账号：每个模板用生成时任务记住的账号（列表每行末尾），到点按账号分批、自动换账号；"
                           f"\n没记账号的旧模板用主界面当前选中的「{self.user_var.get().strip() or '（未填）'}」。账号都要先「保存账号」。",
                  style="Hint.TLabel").grid(row=5, column=1, sticky="w")

        def collect():
            t = sp.parse_time(tm.get())
            if t is None:
                messagebox.showwarning("提示", "时刻格式应为 HH:MM，例如 07:30", parent=dlg)
                return None
            sc.update(mode=mode.get(), freq=next(k for k, v in sp.FREQS.items() if v == freq.get()),
                      weekday=sp.WEEKDAYS.index(wd.get()), time=t.strftime("%H:%M"), rule=rule.get())
            try:
                sc["monthday"] = min(max(int(md.get()), 1), 28)
            except ValueError:
                sc["monthday"] = 1
            if sc["mode"] != "off" and not sc["templates"]:
                messagebox.showwarning("提示", "请先点「用当前任务列表生成」添加任务模板", parent=dlg)
                return None
            sc["account"] = self.user_var.get().strip()
            if sc["mode"] != "off":
                a = self._account(sc["account"])
                if not (a and core.decrypt_password(a.get("pwd") or "")):
                    try:
                        env_ok = core.load_credentials()[0] == sc["account"]
                    except (SystemExit, Exception):
                        env_ok = False
                    if not env_ok and not messagebox.askyesno(
                            "账号密码没有保存",
                            f"定时下载运行时没有人填密码，需要用已保存的账号。\n账号「{sc['account'] or '（空）'}」"
                            "还没有保存密码，先在主界面点「保存账号」。\n\n仍然保存这个定时计划吗？", parent=dlg):
                        return None
            return sp.normalize(sc)

        def save():
            new = collect()
            if new is None:
                return
            if new["mode"] == "windows":
                ok, msg = sp.register_windows_task(new, __file__)
                if not ok:
                    messagebox.showerror("设置失败", f"未能写入 Windows 计划任务：\n{msg}", parent=dlg)
                    return
                self._append_log(f"已写入 Windows 计划任务「{sp.TASK_NAME}」：{sp.describe(new)}")
            elif sp.windows_task_exists():
                ok, msg = sp.delete_windows_task()
                self._append_log("已删除 Windows 计划任务" if ok else f"删除 Windows 计划任务失败：{msg}")
            if new["mode"] == "app" and sp.is_due(new):
                # 刚设置的时间今天已经过了：不要立刻补跑，从下一次开始
                new["last_run"] = clock.now().isoformat(timespec="seconds")
            self.sched = new
            self._save_settings()
            self._show_next_run()
            self.status_var.set("定时下载已保存：" + sp.describe(new))
            dlg.destroy()

        def run_now():
            new = collect()
            if new is None:
                return
            if not new["templates"]:
                messagebox.showwarning("提示", "请先添加任务模板", parent=dlg)
                return
            self.sched = new
            self._save_settings()
            dlg.destroy()
            self._run_schedule(auto=False)

        btns = ttk.Frame(frm)
        btns.grid(row=6, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        ttk.Button(btns, text="按此计划立即运行一次", command=run_now).pack(side="left")
        ttk.Button(btns, text="取消", command=dlg.destroy).pack(side="right")
        ttk.Button(btns, text="保存", style="Accent.TButton", command=save).pack(side="right", padx=(0, 8))
        dlg.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dlg.winfo_width()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dlg.winfo_height()) // 3
        dlg.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    def _append_log(self, line):
        full = f"[{clock.now().strftime('%H:%M:%S')}] {line}"
        tag = ()
        if re.search(r"失败|错误|异常|超时", line):
            tag = ("err",)
        elif re.search(r"警告|无数据", line):
            tag = ("warn",)
        elif re.search(r"\[完成\]|成功|已保存|已生成", line):
            tag = ("ok",)
        if not tag and (line.startswith("====") or line.startswith("----") or line.startswith("== ")):
            tag = ("head",)
        if hasattr(self, "log_last"):
            self.log_last.set(full if len(full) < 150 else full[:148] + "…")
            self.log_last_label.configure(style=f"LogLine{tag[0]}.TLabel" if tag else "LogLine.TLabel")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", full[:10] + " ", ("time",))
        self.log_text.insert("end", line + "\n", tag)
        if int(self.log_text.index("end-1c").split(".")[0]) > 5000:
            self.log_text.delete("1.0", "1000.0")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")
        try:
            self.log_file.write(full + "\n")
            self.log_file.flush()
        except Exception:
            pass

    def _on_close(self):
        if self.proc and self.proc.busy() and not messagebox.askyesno("退出", "数据处理还在进行，确定要退出吗？"):
            return
        if self.running:
            if not messagebox.askyesno("退出", "下载正在进行，确定要退出吗？\n（退出后本次下载将中断）"):
                return
            if core.STOP_EVENT is not None:
                core.STOP_EVENT.set()
            # 非守护线程：确保看不见的后台浏览器被关掉后进程才退出
            threading.Thread(target=core.force_quit, daemon=False).start()
        self._save_settings()
        if self.proc:
            self.proc.save_cfg()
        try:
            self.log_file.close()
        except Exception:
            pass
        self.root.destroy()

    # ================================================================ 命令行自动模式
    def _handle_cli(self):
        args = sys.argv[1:]
        if "--headless" in args:
            self.headless_var.set(True)

        def arg(name):
            if name in args:
                i = args.index(name)
                if i + 1 < len(args):
                    return args[i + 1]
            return None

        bad = []
        for item in (arg("--report") or "").split(";"):
            if not item.strip():
                continue
            p = [x.strip() for x in item.split(",")]
            s, e = (_valid_date(p[1]), _valid_date(p[2])) if len(p) in (3, 4) else (None, None)
            if len(p) in (3, 4) and p[0] in rp.DATE_FIELDS and s and e and s <= e:
                org = p[3] if len(p) == 4 else rp.DEFAULT_ORG
                for a, b in sp.month_pieces(s, min(e, clock.today())):
                    self._add_report_task(org, p[0], a, b)
            else:
                bad.append(item)
        for item in (arg("--transfer") or "").split(";"):
            if not item.strip():
                continue
            p = [x.strip() for x in item.split(",")]
            rng = None
            if len(p) == 3:
                m1, m2 = re.fullmatch(r"(\d{4})-(\d{1,2})", p[1]), re.fullmatch(r"(\d{4})-(\d{1,2})", p[2])
                try:
                    if m1 and m2:
                        rng = month_ranges(int(m1[1]), int(m1[2]), int(m2[1]), int(m2[2]),
                                           bool(self.split_var.get()))
                    elif _valid_date(p[1]) and _valid_date(p[2]):
                        rng = [(_valid_date(p[1]), _valid_date(p[2]))]
                except ValueError:
                    rng = None
            if rng and p[0]:
                for a, b in rng:
                    if a <= b:
                        self._add_transfer_task(p[0], a, b)
            else:
                bad.append(item)
        spec = arg("--sow")
        if spec:
            for item in spec.split(";"):
                if not item.strip():
                    continue
                try:
                    for t in sw.parse_tasks(item):
                        self._add("sow", f"{t['farm']} · {t['stage']}", farm=t["farm"], stage=t["stage"])
                except ValueError:
                    bad.append(item)
        g_codes = []
        if arg("--genetic-codes"):
            try:
                g_codes = gn.codes_from_file(arg("--genetic-codes"))
                self._append_log(f"已从 {arg('--genetic-codes')} 读取国标编码 {len(g_codes)} 个")
            except Exception as e:
                self._append_log(f"读取国标编码文件失败：{e}")
        for item in (arg("--genetic") or "").split(";"):
            if not item.strip():
                continue
            p = [x.strip() for x in re.split(r"[,，]", item)] + ["", ""]
            farm, a, b = p[0], p[1], p[2]
            rng = None
            if not a and not b:
                rng = [("", "")]
            else:
                m1, m2 = re.fullmatch(r"(\d{4})-(\d{1,2})", a), re.fullmatch(r"(\d{4})-(\d{1,2})", b or a)
                try:
                    if m1 and m2:
                        rng = [(x.isoformat(), y.isoformat()) for x, y in
                               month_ranges(int(m1[1]), int(m1[2]), int(m2[1]), int(m2[2]), bool(self.g_split.get()))]
                    elif _valid_date(a) and _valid_date(b or a):
                        rng = [(_valid_date(a).isoformat(), _valid_date(b or a).isoformat())]
                except ValueError:
                    rng = None
            if rng and all(x <= y for x, y in rng):
                farm = "" if farm in ("不限", gn.ALL_FARM_TEXT) else farm
                for x, y in rng:
                    t = gn.make_task(farm, x, y, g_codes)
                    self._add("genetic", gn.task_name(t), trait=t["trait"], farm=farm, start=x, end=y,
                              codes=tuple(g_codes))
            else:
                bad.append(item)
        if arg("--ebv-codes"):
            try:
                e_codes = gn.codes_from_file(arg("--ebv-codes"))
            except Exception as e:
                e_codes = []
                self._append_log(f"读取育种值国标编码文件失败：{e}")
            if e_codes:
                self._append_log(f"已从 {arg('--ebv-codes')} 读取国标编码 {len(e_codes)} 个（育种值查询）")
                self._add("ebv", ev.task_name(ev.make_task(e_codes)), codes=tuple(e_codes))
            else:
                bad.append("--ebv-codes " + arg("--ebv-codes"))
        if arg("--ped-codes"):
            try:
                p_codes = gn.codes_from_file(arg("--ped-codes"))
            except Exception as e:
                p_codes = []
                self._append_log(f"读取系谱查询国标编码文件失败：{e}")
            p_farms = split_names(arg("--ped-farms") or "") or list(self.lists[LIST_PEDIGREE])
            p_status = {"在场": "只查在场", "离场": "只查离场"}.get(arg("--ped-status") or "", pd.STATUS_DEFAULT)
            if p_codes and p_farms:
                t = pd.make_task(p_codes, p_farms, p_status)
                self._add("pedigree", pd.task_name(t), codes=tuple(t["codes"]), farms=tuple(t["farms"]),
                          status=p_status)
            else:
                bad.append("--ped-codes " + arg("--ped-codes") + "（缺少编码或场）")
        for b in bad:
            self._append_log(f"忽略无效的命令行任务：{b}")
        self._refresh_count()
        if "--run-schedule" in args:
            # 由 Windows 计划任务启动：按保存的计划运行，跑完自动退出
            self._append_log(f"由计划任务启动：{sp.describe(self.sched)}")
            if clock.differs_from_pc() and not sp.due_today(self.sched):
                # 选了别的时区时计划任务每天都触发（见 schtasks_create_args），不是计划日就直接退出
                self._append_log(f"按设定时区（{clock.label(clock.offset())}）今天不是计划日，程序自动退出")
                self.root.after(1500, self._on_close)
                return
            self.root.after(800, lambda: self._run_schedule(auto=True) or self._after_auto_run())
            return
        if self.tasks:
            self._append_log(f"已从命令行载入 {len(self.tasks)} 个任务，自动开始 …")
            self.root.after(600, self._start)


def refresh_schedule_task():
    """改名后（程序文件换成 FPF数据助手.exe）重建 Windows 计划任务，删掉指向旧程序的旧任务。没设定时下载就什么也不做。"""
    try:
        sched = sp.normalize(load_settings().get("schedule"))
        if sched.get("mode") == "windows" and sched.get("templates") and sp.windows_task_exists():
            return 0 if sp.register_windows_task(sched)[0] else 1
    except Exception:
        return 1
    return 0


def main():
    args = sys.argv[1:]
    if "--selftest" in args:                       # 打包后自检 / 小更新安装前试启动
        i = args.index("--out") + 1 if "--out" in args else 0
        import yz_selftest
        return yz_selftest.run(args[i] if 0 < i < len(args) else os.getcwd())
    if "--update" in args:                         # 用小更新包更新：--update 文件.zip
        i = args.index("--update") + 1
        import yz_update
        return yz_update.update_from_file(args[i]) if i < len(args) else 2
    if "--refresh-schedule" in args:               # 安装程序装完后调用：让 Windows 计划任务指向新的程序文件
        return refresh_schedule_task()
    import app_fpf
    if app_fpf.is_command_line(args):              # 数据处理的命令行：--cli / --judge（和独立版 FPF 相同）
        return app_fpf.run_command_line(args)
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
        try:
            # 有了自己的应用 ID，任务栏才显示窗口图标；否则显示 exe 自带的图标（小更新不会换 exe）
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_USER_MODEL_ID)
        except Exception:
            pass
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    sys.exit(main())
