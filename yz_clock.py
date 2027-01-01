"""软件里用到的「现在」：默认跟随电脑的时区；设置里选了时区就按那个时区算。

日期快捷按钮（今天 / 本月 / 去年……）、日志和各种记录里的时间、按日期建的文件夹和文件名、
定时下载的时刻都从这里取时间。时区用固定的 UTC 偏移（北京时间 = UTC+8），不处理夏令时。
"""
import datetime
import time

_OFFSET = {"min": None}          # 设定时区相对 UTC 的分钟数；None = 跟随电脑

# 设置里的选项：(分钟数或 None, 显示文字)
CHOICES = [
    (None, "跟随电脑"),
    (480, "UTC+8 北京时间"),
    (-720, "UTC-12"), (-660, "UTC-11"), (-600, "UTC-10 夏威夷"), (-540, "UTC-9 阿拉斯加"),
    (-480, "UTC-8 洛杉矶（冬令时）"), (-420, "UTC-7 丹佛（冬令时）"), (-360, "UTC-6 芝加哥 / 墨西哥城"),
    (-300, "UTC-5 纽约（冬令时）"), (-240, "UTC-4"), (-180, "UTC-3 圣保罗 / 布宜诺斯艾利斯"),
    (-120, "UTC-2"), (-60, "UTC-1"), (0, "UTC+0 伦敦（冬令时）"), (60, "UTC+1 巴黎 / 柏林（冬令时）"),
    (120, "UTC+2 开罗"), (180, "UTC+3 莫斯科"), (240, "UTC+4 迪拜"), (300, "UTC+5 塔什干"),
    (330, "UTC+5:30 新德里"), (360, "UTC+6 阿拉木图"), (420, "UTC+7 曼谷 / 河内 / 雅加达"),
    (540, "UTC+9 东京 / 首尔"), (600, "UTC+10 悉尼（冬令时）"), (660, "UTC+11"), (720, "UTC+12 奥克兰"),
    (780, "UTC+13"), (840, "UTC+14"),
]


def set_offset(minutes):
    """设定时区（分钟数）；None = 跟随电脑。非法值按跟随电脑处理。"""
    try:
        _OFFSET["min"] = None if minutes is None else int(minutes)
    except (TypeError, ValueError):
        _OFFSET["min"] = None
    if _OFFSET["min"] is not None and not -720 <= _OFFSET["min"] <= 840:
        _OFFSET["min"] = None


def offset():
    return _OFFSET["min"]


def pc_offset_minutes(at=None):
    """电脑当前时区相对 UTC 的分钟数（含夏令时）。"""
    t = time.localtime(at if at is not None else time.time())
    return int((t.tm_gmtoff or 0) // 60)


def differs_from_pc():
    """设定的时区和电脑时区不同（这时定时下载要换算）。"""
    return _OFFSET["min"] is not None and _OFFSET["min"] != pc_offset_minutes()


def now():
    """现在（不带时区的 datetime，按设定时区）。"""
    if _OFFSET["min"] is None:
        return datetime.datetime.now()
    return (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(minutes=_OFFSET["min"])
            ).replace(tzinfo=None)


def today():
    return now().date()


def from_timestamp(ts):
    """把时间戳（如文件修改时间）换成设定时区的 datetime。"""
    if _OFFSET["min"] is None:
        return datetime.datetime.fromtimestamp(ts)
    return (datetime.datetime.fromtimestamp(ts, datetime.timezone.utc)
            + datetime.timedelta(minutes=_OFFSET["min"])).replace(tzinfo=None)


def strftime(fmt, ts=None):
    """同 time.strftime(fmt)，按设定时区。"""
    return (now() if ts is None else from_timestamp(ts)).strftime(fmt)


def to_pc_time(hhmm_time):
    """把设定时区的钟点换成电脑时区的钟点：返回 (datetime.time, 跨了几天 -1 / 0 / +1)。"""
    if _OFFSET["min"] is None:
        return hhmm_time, 0
    delta = pc_offset_minutes() - _OFFSET["min"]
    total = hhmm_time.hour * 60 + hhmm_time.minute + delta
    days, rest = divmod(total, 24 * 60)
    return datetime.time(rest // 60, rest % 60), days


def label(minutes=None):
    """显示用：UTC+8 / UTC-5:30。"""
    m = pc_offset_minutes() if minutes is None else minutes
    sign = "+" if m >= 0 else "-"
    h, mm = divmod(abs(m), 60)
    return f"UTC{sign}{h}" + (f":{mm:02d}" if mm else "")
