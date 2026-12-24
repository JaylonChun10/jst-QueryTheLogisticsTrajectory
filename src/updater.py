"""GitHub stable releases for the Windows one-file application."""
import hashlib
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import time
from dataclasses import dataclass

import requests

from release_info import REPOSITORY, VERSION

EXE = Path(sys.executable)
DIRECTORY = EXE.parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
ASSET = "lookexpress-windows-x64.exe"


@dataclass(frozen=True)
class Release:
    tag: str
    notes: str
    page: str
    url: str
    size: int
    digest: str


def version(tag):
    if not re.fullmatch(r"v?[0-9]+\.[0-9]+\.[0-9]+", tag):
        raise ValueError("仅支持 v主版本.次版本.修订号 格式的正式版")
    return tuple(map(int, tag.lstrip("v").split(".")))


def _metadata():
    api = f"https://api.github.com/repos/{REPOSITORY}/releases/latest"
    with requests.get(api, timeout=(5, 12), allow_redirects=False) as response:
        if response.status_code in (403, 429):
            url = f"https://github.com/{REPOSITORY}/releases/latest/download/update.json"
            # Keep stale Latest redirects from pinning clients to a previous tag.
            with requests.get(url, params={"check": time.time_ns()}, timeout=(5, 12)) as fallback:
                if fallback.status_code != 200:
                    raise ValueError("GitHub 暂时限制了访问，请稍后再试。")
                return fallback.json()
        if response.status_code == 404:
            raise ValueError(f"请确认 {REPOSITORY} 是公开仓库且已发布正式版。")
        response.raise_for_status()
        if response.status_code != 200:
            raise ValueError("请检查更新源，仓库地址可能已变更。")
        return response.json()


def latest():
    data = _metadata()
    tag = data["tag_name"]
    if data["draft"] or data["prerelease"] or version(tag) <= version(VERSION):
        return None
    base = f"https://github.com/{REPOSITORY}/releases"
    asset = next((a for a in data["assets"] if a["name"] == ASSET), None)
    url = f"{base}/download/{tag}/{ASSET}"
    if not asset or asset["browser_download_url"].casefold() != url.casefold():
        raise ValueError(f"发布页缺少匹配的 {ASSET}")
    digest = asset.get("digest") or ""
    if not re.fullmatch(r"sha256:[0-9a-f]{64}", digest) or not 0 < asset["size"] <= 256 * 1024**2:
        raise ValueError("安装包大小异常或缺少 SHA-256 校验值。")
    return Release(tag, data.get("body") or "", f"{base}/tag/{tag}", url,
                   asset["size"], digest.split(":")[1])


def download(release):
    checksum = hashlib.sha256()
    with tempfile.NamedTemporaryFile(dir=DIRECTORY, delete=False, suffix=".part") as f:
        path = Path(f.name)
    try:
        with requests.get(release.url, stream=True, timeout=(8, 30)) as response:
            response.raise_for_status()
            with path.open("wb") as out:
                for chunk in response.iter_content(256 * 1024):
                    if out.tell() + len(chunk) > release.size:
                        raise ValueError("下载超出预期大小")
                    checksum.update(chunk)
                    out.write(chunk)
                if out.tell() != release.size or checksum.hexdigest() != release.digest:
                    raise ValueError("文件不完整或 SHA-256 校验失败，已取消升级。")
        return path
    except Exception:
        path.unlink(missing_ok=True)
        raise


def launch_checked(exe, smoke=False, timeout=45):
    # A successful Popen only confirms that the one-file bootloader started.
    with tempfile.TemporaryDirectory() as folder:
        marker = Path(folder) / "ready"
        env = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1",
                   LOOKEXPRESS_READY=str(marker))
        args = [str(exe)] + (["--smoke-test"] if smoke else [])
        proc = subprocess.Popen(args, cwd=exe.parent, env=env)
        deadline = time.monotonic() + timeout
        while not marker.exists():
            if proc.poll() is not None:
                raise OSError("新版在主窗口打开前退出。")
            if time.monotonic() >= deadline:
                raise OSError("等待新版主窗口超时，请关闭可能残留的启动错误弹窗。")
            time.sleep(0.1)
        if smoke:
            if proc.wait(timeout=15) or marker.read_text() != VERSION:
                raise OSError("安装包启动测试失败或版本不一致。")


def replace_and_launch(path):
    # Windows allows renaming an in-use executable on local NTFS volumes.
    # Keep the previous version until the next successful download.
    backup = EXE.with_suffix(".exe.bak")
    EXE.replace(backup)
    try:
        path.rename(EXE)
        try:
            launch_checked(EXE)
        except Exception:
            EXE.rename(path)
            raise
    except Exception as exc:
        backup.rename(EXE)
        raise OSError(f"{exc} 已恢复旧版。") from exc
