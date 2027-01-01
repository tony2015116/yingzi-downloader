# -*- coding: utf-8 -*-
"""
小更新：只换程序代码，不重新下载整个程序
================================================================
程序文件夹里有两部分：
    影子科技数据下载器.exe + _internal\\   Python 和各种库（运行环境），很少变
    app\\<版本>\\                          程序代码本身，每次发版都变
小更新包（yingzi-downloader-update.zip，几百 KB）就是一个 app\\<版本> 文件夹。安装时：
    逐个文件核对 SHA-256 → 放到旧版本旁边 → 用新版本启动一次自检 → 通过才改用新版本。
上一个版本保留，新版本打不开时 exe 自动退回上一个版本（packaging/yingzi_app.py）。
运行环境换了（库升级等）时小更新包装不上，提示下载一次完整的程序。

只有点「检查更新」时才访问网络。参照 tidyppt-station 的做法。
"""

from __future__ import annotations

import hashlib
import yz_clock as clock
import http.client
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
import zipfile
from dataclasses import dataclass
from pathlib import Path

from yz_version import __version__

NAME = "yingzi-downloader"
RELEASES = "https://github.com/tony2015116/yingzi-downloader/releases"
LATEST = RELEASES + "/latest"
ASSET = "yingzi-downloader-update.zip"
DOWNLOAD = RELEASES + "/download/v{version}/" + ASSET
SETUP_ASSET = "yingzi-downloader-setup.exe"
MAX_BYTES = 50_000_000
CHECK_SECONDS = 180
SELFTEST_FILE = "selftest.txt"
APP_ENV = "YINGZI_APP"          # 只用这个版本文件夹启动（安装前试启动新版本时用）


class UpdateError(Exception):
    """原样显示给用户。程序没有被改动。"""


class NeedsFullProgram(UpdateError):
    pass


@dataclass
class Release:
    version: str
    url: str = ""        # 小更新包地址；"" = 这个版本没有小更新包
    size: int = 0


def numbers(version: str) -> tuple:
    if not re.fullmatch(r"\d+(\.\d+){1,3}", version or ""):
        raise UpdateError(f"不认识的版本号：{version}")
    return tuple(int(n) for n in version.split("."))


def exe_dir() -> Path:
    return Path(sys.executable).parent


def app_root() -> Path | None:
    """exe 的 app 文件夹；源码运行（不是打包的程序）时为 None。"""
    if not getattr(sys, "frozen", False):
        return None
    root = exe_dir() / "app"
    return root if root.is_dir() else None


def runtime() -> str:
    return (Path(sys._MEIPASS) / "runtime.txt").read_text(encoding="utf-8").strip()


def note(text: str) -> None:
    """写进程序目录的「更新记录.log」。"""
    import datetime
    try:
        base = exe_dir() if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
        with open(base / "更新记录.log", "a", encoding="utf-8") as f:
            f.write(f"[{clock.now():%Y-%m-%d %H:%M:%S}] {text}\n")
    except OSError:
        pass


# --------------------------------------------------------------------------- GitHub
def _open(url: str, timeout: int):
    return urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": NAME}), timeout=timeout)


def _reason(error: Exception) -> str:
    if isinstance(error, urllib.error.HTTPError) and error.code in (403, 429):
        why = f"GitHub 暂时不接受这个网络的访问（代码 {error.code}），通常是同一网络访问太多，过一会儿再试"
    elif isinstance(error, urllib.error.HTTPError):
        why = f"GitHub 没有正常回答（代码 {error.code}），请稍后再试"
    else:
        why = f"连不上 GitHub（{getattr(error, 'reason', None) or error}），请检查网络后再试"
    return f"{why}。也可以点「打开发布页」，用浏览器下载 {ASSET}，再点「从文件更新」。"


def latest() -> Release:
    """GitHub 上最新的版本。用普通网页地址而不是 API（API 每个网络每小时只允许 60 次）：
    releases/latest 会跳转到 releases/tag/v<版本>。"""
    try:
        with _open(LATEST, 20) as answer:
            found = re.search(r"/releases/tag/v?([^/?#]+)$", answer.geturl())
        if not found:
            raise UpdateError("在 GitHub 上没有找到发布的版本，请稍后再试，或点「打开发布页」查看。")
        release = Release(found[1])
        if not is_newer(release):
            return release
        url = DOWNLOAD.format(version=release.version)
        try:
            with _open(url, 20) as answer:          # 这里只读大小
                release.url, release.size = url, int(answer.headers.get("Content-Length") or 0)
        except urllib.error.HTTPError as error:
            if error.code != 404:                   # 404：这个版本没有小更新包
                raise
        return release
    except (OSError, ValueError, http.client.HTTPException) as error:
        raise UpdateError(_reason(error)) from None


def is_newer(release: Release) -> bool:
    return numbers(release.version) > numbers(__version__)


def download(release: Release, folder: Path) -> Path:
    target = folder / ASSET
    total = 0
    try:
        with _open(release.url, 30) as answer, open(target, "wb") as handle:
            while True:
                chunk = answer.read(1 << 16)
                if not chunk:
                    break
                total += len(chunk)
                if total > MAX_BYTES:
                    raise UpdateError("更新包太大，没有更新。")
                handle.write(chunk)
    except (OSError, http.client.HTTPException) as error:
        raise UpdateError(f"更新包没有下载完。{_reason(error)}") from None
    if release.size and total != release.size:
        raise UpdateError("下载的更新包不完整，请再试一次。")
    return target


# --------------------------------------------------------------------------- 安装
def _manifest(archive: zipfile.ZipFile) -> dict:
    try:
        manifest = json.loads(archive.read("manifest.json"))
        if manifest["name"] != NAME or not isinstance(manifest["files"], dict):
            raise KeyError
        numbers(manifest["version"])
        manifest["runtime"]
    except (KeyError, ValueError, TypeError):
        raise UpdateError(f"这不是影子科技数据下载器的更新包（{ASSET}）。") from None
    return manifest


def _unpack(archive: zipfile.ZipFile, manifest: dict, folder: Path) -> None:
    """只放清单里的文件，每个都核对 SHA-256。"""
    names = [info.filename for info in archive.infolist() if not info.is_dir()]
    if sorted(names) != sorted(["manifest.json", *manifest["files"]]):
        raise UpdateError("更新包里的文件和清单不一致，没有更新。")
    if sum(info.file_size for info in archive.infolist()) > MAX_BYTES:
        raise UpdateError("更新包太大，没有更新。")
    for name in names:
        parts = name.split("/")
        if "\\" in name or ":" in name or any(part in ("", ".", "..") for part in parts):
            raise UpdateError("更新包里有不正常的文件名，没有更新。")
        data = archive.read(name)
        if name != "manifest.json" and hashlib.sha256(data).hexdigest() != manifest["files"][name]:
            raise UpdateError(f"更新包里的 {name} 已损坏，没有更新。")
        target = folder.joinpath(*parts)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)


def _starts(folder: Path) -> str:
    """用新版本启动一次自检；返回出错原因，没问题返回 ""。"""
    with tempfile.TemporaryDirectory() as out:
        try:
            result = subprocess.run([sys.executable, "--selftest", "--out", out], timeout=CHECK_SECONDS,
                                    env={**os.environ, APP_ENV: str(folder)})
        except (OSError, subprocess.TimeoutExpired) as error:
            return str(error)
        if result.returncode == 0:
            return ""
        try:
            lines = Path(out, SELFTEST_FILE).read_text(encoding="utf-8").splitlines()
        except OSError:
            lines = []
        return next((line for line in lines if line.startswith("ERROR")), f"代码 {result.returncode}")


def install(package: Path, root: Path, this_runtime: str, starts=_starts) -> str:
    """安装小更新包并改用新版本，返回新版本号。出任何问题，正在用的版本都保持不变（UpdateError）。"""
    try:
        archive = zipfile.ZipFile(package)
    except (OSError, zipfile.BadZipFile):
        raise UpdateError("更新包打不开，可能没有下载完整。") from None
    with archive:
        manifest = _manifest(archive)
        version = manifest["version"]
        if numbers(version) <= numbers(__version__):
            raise UpdateError(f"更新包是 {version}，现在用的是 {__version__}，不用更新。")
        if current_version(root) == version:
            raise UpdateError(f"已经更新到 {version}，重新打开程序就会使用它。")
        if manifest["runtime"] != this_runtime:
            raise NeedsFullProgram(f"{version} 换了运行环境，小更新包不能用，需要下载一次完整的程序（{SETUP_ASSET}）。")
        new = root / f".new-{version}"
        try:
            shutil.rmtree(new, ignore_errors=True)
            new.mkdir()
            _unpack(archive, manifest, new)
            problem = starts(new)
            if problem:
                raise UpdateError(f"新版本 {version} 在这台电脑上没能启动，继续用 {__version__}。（{problem}）")
            target = root / version
            if target.exists():                     # 上次没装成留下的，不是正在用的
                shutil.rmtree(target)
            os.replace(new, target)
            _write_current(root, version)
        except (OSError, zipfile.BadZipFile) as error:
            raise UpdateError(f"没有更新：{error}。请确认程序所在的文件夹可以写入。") from None
        finally:
            shutil.rmtree(new, ignore_errors=True)
    _remove_old(root, keep={version, __version__})
    return version


def current_version(root: Path) -> str:
    try:
        return (root / "current.txt").read_text(encoding="utf-8").strip()
    except OSError:
        return ""


def _write_current(root: Path, version: str) -> None:
    temporary = root / "current.tmp"
    temporary.write_text(version, encoding="utf-8")
    os.replace(temporary, root / "current.txt")


def _remove_old(root: Path, keep: set) -> None:
    for folder in root.iterdir():
        if folder.is_dir() and folder.name not in keep and re.fullmatch(r"\d+(\.\d+)+", folder.name):
            shutil.rmtree(folder, ignore_errors=True)


def update_from_file(package: str) -> int:
    """命令行：影子科技数据下载器.exe --update 文件.zip"""
    root = app_root()
    if root is None:
        note("不是打包的程序，不能用小更新包（源码运行请用 git pull）")
        return 2
    try:
        version = install(Path(package), root, runtime())
        note(f"已更新到 {version}。")
        return 0
    except UpdateError as error:
        note(f"没有更新：{error}")
        return 1
