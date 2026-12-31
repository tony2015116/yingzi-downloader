"""界面配色：浅色 / 深色两套。

启动时按设置（浅色 / 深色 / 跟随系统）选一套，app_gui 把它填进 C、STATE_COLOR 等字典再搭界面；
切换要重启软件（Tk 控件的颜色是创建时定的，换主题等于整个界面重搭一遍）。
"""
import sys

LIGHT = {
    "C": {
        "window": "#F2F4F3", "page": "#FFFFFF", "card_border": "#E3E7E5", "seg": "#EEF1EF", "foot": "#FAFBFA",
        "card": "#FFFFFF", "head": "#F6F7F8", "field": "#FFFFFF",
        "border": "#DDE1E5", "line": "#C9CED3",
        "text": "#1F2328", "label": "#4B5560", "muted": "#5B6570", "faint": "#A7ADB3", "sub": "#6B7570",
        "accent": "#0F7A3C", "accent_hover": "#0A6431", "accent_soft": "#EAF5EE", "accent_text": "#0F7A3C",
        "on_accent": "#FFFFFF",
        "strip": "#F4F8F5", "strip_border": "#D3E6D9", "strip_sep": "#C3C9CF",
        "dark": "#1F2328", "dark_hover": "#3A4048",
        "danger": "#C42B1C", "danger_soft": "#FDECEC",
        "stripe": "#F8FAF9", "select": "#D9EFE1",
        "log_bg": "#FAFBFB", "log_fg": "#1F2328", "log_time": "#8A939C",
        "trough": "#E3E6E9", "scroll": "#E3E6E9", "scroll_active": "#D3D8DC", "heading_active": "#EEF0F2",
        "disabled_bg": "#F3F4F5", "tab_hover": "#F7F9F8", "shadow": "#1F2A24", "shadow_alpha": 0.10,
    },
    "STATE_COLOR": {"wait": "#5B6570", "start": "#9A5B00", "ok": "#0F7A3C", "empty": "#7A5D00", "fail": "#B42318",
                    "stopped": "#B54708", "cancel": "#6B7280", "skip": "#1F6F8B"},
    "STATE_BG": {"start": "#FFF4D6", "ok": "#E8F5EC", "empty": "#FBF6E2", "fail": "#FDE8E7",
                 "stopped": "#FFEFE0", "cancel": "#F1F2F4", "skip": "#E8F2F6"},
    "LOG_COLOR": {"ok": "#0F7A3C", "err": "#B42318", "warn": "#9A5B00", "head": "#1F6F8B"},
    "CHECK": {  # 名字: (勾选, 底色, 边框)
        "off": (False, "#FFFFFF", "#A7ADB3"), "hover": (False, "#FFFFFF", "#0F7A3C"),
        "on": (True, "#0F7A3C", "#0F7A3C"),
        "dis_off": (False, "#F3F4F5", "#D0D4D8"), "dis_on": (True, "#A9CDB6", "#A9CDB6"),
    },
    # 圆角底图：名字 -> 每种按钮的 (普通, 悬停, 按下, 不可用) 的 (底色, 边框色)
    "ROUND": {
        "btn": [("#FFFFFF", "#D5DAD7"), ("#F4F6F5", "#C4CBC7"), ("#E9ECEB", "#BFC7C2"), ("#F4F5F5", "#E3E6E4")],
        "accent": [("#0F7A3C", "#0F7A3C"), ("#0B6A33", "#0B6A33"), ("#095C2C", "#095C2C"), ("#B9C9BF", "#B9C9BF")],
        "dark": [("#1F2328", "#1F2328"), ("#3A4048", "#3A4048"), ("#2A2F35", "#2A2F35"), ("#B9BEC3", "#B9BEC3")],
        "danger": [("#FFFFFF", "#F0C7C3"), ("#FDF1F0", "#E9AFA9"), ("#FBE4E2", "#E39E97"), ("#F4F5F5", "#E3E6E4")],
        "chip": [("#F2F4F3", "#F2F4F3"), ("#E7EBE9", "#E7EBE9"), ("#DDE3E0", "#DDE3E0"), ("#F4F5F5", "#F4F5F5")],
        "chipon": [("#E8F5EC", "#E8F5EC"), ("#DDF0E4", "#DDF0E4"), ("#D2EADB", "#D2EADB"), ("#F4F5F5", "#F4F5F5")],
        "seg": [("#EEF1EF", "#EEF1EF"), ("#E4E8E6", "#E4E8E6"), ("#DCE1DE", "#DCE1DE"), ("#EEF1EF", "#EEF1EF")],
        "segon": [("#FFFFFF", "#E0E5E2"), ("#FFFFFF", "#D5DBD7"), ("#FFFFFF", "#D5DBD7"), ("#FFFFFF", "#E0E5E2")],
        "field": [("#FFFFFF", "#D5DAD7"), ("#FFFFFF", "#0F7A3C"), ("#FFFFFF", "#0F7A3C"), ("#F4F5F5", "#E3E6E4")],
    },
    # 胶囊小标签：名字 -> (底色, 字色)
    "PILL": {"Pill": ("#EEF1EF", "#1F2328"), "PillOk": ("#E8F5EC", "#0F7A3C"), "PillSkip": ("#E8F2F6", "#1F6F8B"),
             "PillFail": ("#FDE8E7", "#B42318"), "PillRun": ("#FFF4D6", "#9A5B00")},
    # 数据处理页（fpf.gui）里用到的颜色
    "FPF": {"log_bg": "#FAFBFB", "log_fg": "#1F2328", "select": "#D9EFE1", "border": "#DDE1E5",
            "dim": "#888888", "sub": "#555555", "note": "#666666", "blue": "#0550AE", "red": "#CF222E",
            "gold": "#BF8700",
            "log": {"success": "#0F7A3C", "info": "#1F6F8B", "step": "#1F6F8B", "warn": "#9A5B00",
                    "danger": "#B42318", "file": "#1F6F8B", "val": "#1F6F8B", "field": "#0F7A3C",
                    "dim": "#8A939C", "dangertext": "#B42318"}},
}

DARK = {
    "C": {
        "window": "#131715", "page": "#1C211F", "card_border": "#2B322F", "seg": "#262C29", "foot": "#202523",
        "card": "#1C211F", "head": "#232927", "field": "#1C211F",
        "border": "#333B37", "line": "#46504B",
        "text": "#E4E9E6", "label": "#B7C0BB", "muted": "#9AA49F", "faint": "#68716D", "sub": "#8F9994",
        "accent": "#2E9E5D", "accent_hover": "#3AB06C", "accent_soft": "#1D3527", "accent_text": "#5CC98B",
        "on_accent": "#FFFFFF",
        "strip": "#1D2722", "strip_border": "#2C3D33", "strip_sep": "#46504B",
        "dark": "#3A4440", "dark_hover": "#47524D",
        "danger": "#F2766C", "danger_soft": "#3A2422",
        "stripe": "#202624", "select": "#264833",
        "log_bg": "#181D1B", "log_fg": "#D9DFDC", "log_time": "#7B8681",
        "trough": "#2A302D", "scroll": "#3A423E", "scroll_active": "#4A544F", "heading_active": "#2B322F",
        "disabled_bg": "#232826", "tab_hover": "#222826", "shadow": "#000000", "shadow_alpha": 0.35,
    },
    "STATE_COLOR": {"wait": "#9AA49F", "start": "#E8B150", "ok": "#5CC98B", "empty": "#D9C062", "fail": "#F2766C",
                    "stopped": "#F0A060", "cancel": "#8C949A", "skip": "#62B6D3"},
    "STATE_BG": {"start": "#342B17", "ok": "#1C3125", "empty": "#302C18", "fail": "#3A2220",
                 "stopped": "#36271A", "cancel": "#232827", "skip": "#18303A"},
    "LOG_COLOR": {"ok": "#5CC98B", "err": "#F2766C", "warn": "#E8B150", "head": "#62B6D3"},
    "CHECK": {
        "off": (False, "#1C211F", "#5D6763"), "hover": (False, "#1C211F", "#2E9E5D"),
        "on": (True, "#2E9E5D", "#2E9E5D"),
        "dis_off": (False, "#232826", "#3A423E"), "dis_on": (True, "#2D4A39", "#2D4A39"),
    },
    "ROUND": {
        "btn": [("#262C29", "#3A433F"), ("#2D3430", "#4A5450"), ("#323A36", "#535E59"), ("#222725", "#2E3532")],
        "accent": [("#2E9E5D", "#2E9E5D"), ("#3AB06C", "#3AB06C"), ("#268A50", "#268A50"), ("#2D4A39", "#2D4A39")],
        "dark": [("#3A4440", "#3A4440"), ("#47524D", "#47524D"), ("#333C38", "#333C38"), ("#2A302D", "#2A302D")],
        "danger": [("#262C29", "#6A3532"), ("#33292A", "#874440"), ("#3A2A29", "#9A4C47"), ("#222725", "#2E3532")],
        "chip": [("#262C29", "#262C29"), ("#2E3531", "#2E3531"), ("#353D39", "#353D39"), ("#222725", "#222725")],
        "chipon": [("#1D3527", "#1D3527"), ("#234030", "#234030"), ("#294A37", "#294A37"), ("#222725", "#222725")],
        "seg": [("#262C29", "#262C29"), ("#2E3531", "#2E3531"), ("#353D39", "#353D39"), ("#262C29", "#262C29")],
        "segon": [("#3A433F", "#3A433F"), ("#424C47", "#424C47"), ("#424C47", "#424C47"), ("#3A433F", "#3A433F")],
        "field": [("#1F2422", "#3A433F"), ("#1F2422", "#2E9E5D"), ("#1F2422", "#2E9E5D"), ("#222725", "#2E3532")],
    },
    "PILL": {"Pill": ("#2A302D", "#E4E9E6"), "PillOk": ("#1C3125", "#5CC98B"), "PillSkip": ("#18303A", "#62B6D3"),
             "PillFail": ("#3A2220", "#F2766C"), "PillRun": ("#342B17", "#E8B150")},
    "FPF": {"log_bg": "#181D1B", "log_fg": "#D9DFDC", "select": "#264833", "border": "#333B37",
            "dim": "#8F9994", "sub": "#A8B1AC", "note": "#9AA49F", "blue": "#62B6D3", "red": "#F2766C",
            "gold": "#E8B150",
            "log": {"success": "#5CC98B", "info": "#62B6D3", "step": "#62B6D3", "warn": "#E8B150",
                    "danger": "#F2766C", "file": "#62B6D3", "val": "#62B6D3", "field": "#5CC98B",
                    "dim": "#7B8681", "dangertext": "#F2766C"}},
}

THEMES = {"light": LIGHT, "dark": DARK}
CHOICES = {"system": "跟随系统", "light": "浅色", "dark": "深色"}     # 设置里的选项


def system_is_dark() -> bool:
    """Windows「设置 › 个性化 › 颜色 › 应用模式」选了深色。其他系统一律按浅色。"""
    if not sys.platform.startswith("win"):
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as k:
            return winreg.QueryValueEx(k, "AppsUseLightTheme")[0] == 0
    except Exception:
        return False


def resolve(choice) -> str:
    """设置值（system / light / dark）-> 实际用的主题名（light / dark）。"""
    if choice == "dark":
        return "dark"
    if choice == "light":
        return "light"
    return "dark" if system_is_dark() else "light"


def dark_title_bar(root, on=True):
    """Windows 10 1809+ / 11：标题栏跟着变深色（不支持的系统什么也不做）。"""
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes
        root.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(root.winfo_id()) or root.winfo_id()
        val = ctypes.c_int(1 if on else 0)
        for attr in (20, 19):          # DWMWA_USE_IMMERSIVE_DARK_MODE（新 / 旧版本号）
            if ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attr, ctypes.byref(val), ctypes.sizeof(val)) == 0:
                break
    except Exception:
        pass
