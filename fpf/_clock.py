"""时间：嵌在下载器里时跟着下载器的「时区」设置（yz_clock）；单独运行时用电脑时间。"""
import datetime
import time

try:
    from yz_clock import from_timestamp, now, strftime  # noqa: F401
except ImportError:                                      # 单独运行数据处理工具
    def now():
        return datetime.datetime.now()

    def from_timestamp(ts):
        return datetime.datetime.fromtimestamp(ts)

    def strftime(fmt, ts=None):
        return time.strftime(fmt) if ts is None else time.strftime(fmt, time.localtime(ts))
