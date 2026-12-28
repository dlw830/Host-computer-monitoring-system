"""GitHub Releases update discovery, download, verification and self replacement."""

from __future__ import annotations

import ctypes
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import time
from dataclasses import dataclass
from typing import Callable
from urllib.request import Request, urlopen


DEFAULT_REPOSITORY = "dlw830/Host-computer-monitoring-system"
API_ROOT = "https://api.github.com"
USER_AGENT = "LiHua-Smart-Control-Updater"
VERSION_PATTERN = re.compile(r"^[vV]?(\d+)\.(\d+)(?:\.(\d+))?$")
EXE_PATTERN = re.compile(r"^LiHua-V(\d+\.\d+(?:\.\d+)?)\.exe$", re.IGNORECASE)


class UpdateError(RuntimeError):
    pass


class UpdateCancelled(UpdateError):
    pass


@dataclass(frozen=True)
class ReleaseAsset:
    name: str
    url: str
    size: int


@dataclass(frozen=True)
class ReleaseInfo:
    version: str
    tag: str
    name: str
    notes: str
    html_url: str
    executable: ReleaseAsset
    checksums: ReleaseAsset


def parse_version(value: str) -> tuple[int, int, int]:
    match = VERSION_PATTERN.fullmatch(str(value).strip())
    if not match:
        raise UpdateError(f"无法识别的版本号: {value}")
    return tuple(int(part or 0) for part in match.groups())


def select_latest_release(payload: list[dict]) -> ReleaseInfo:
    releases = []
    for item in payload:
        if item.get("draft") or item.get("prerelease"):
            continue
        try:
            version = parse_version(item.get("tag_name", ""))
        except UpdateError:
            continue
        assets = item.get("assets", [])
        executable = None
        checksums = None
        for raw in assets:
            name = str(raw.get("name", ""))
            match = EXE_PATTERN.fullmatch(name)
            if match and parse_version(match.group(1)) == version:
                executable = ReleaseAsset(
                    name, str(raw.get("browser_download_url", "")), int(raw.get("size") or 0)
                )
            elif name == "SHA256SUMS.sha256":
                checksums = ReleaseAsset(
                    name, str(raw.get("browser_download_url", "")), int(raw.get("size") or 0)
                )
        if executable and checksums and executable.url and checksums.url:
            releases.append(
                (
                    version,
                    ReleaseInfo(
                        version=str(item.get("tag_name", "")).lstrip("vV"),
                        tag=str(item.get("tag_name", "")),
                        name=str(item.get("name") or item.get("tag_name") or ""),
                        notes=str(item.get("body") or ""),
                        html_url=str(item.get("html_url", "")),
                        executable=executable,
                        checksums=checksums,
                    ),
                )
            )
    if not releases:
        raise UpdateError("GitHub Releases 中没有可用的语义版本、EXE 和 SHA256SUMS.sha256")
    return max(releases, key=lambda item: item[0])[1]


def github_releases(repository: str = DEFAULT_REPOSITORY) -> ReleaseInfo:
    if not re.fullmatch(r"[\w.-]+/[\w.-]+", repository):
        raise UpdateError("GitHub 仓库名称格式错误")
    request = Request(
        f"{API_ROOT}/repos/{repository}/releases?per_page=30",
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": USER_AGENT,
            "X-GitHub-Api-Version": "2022-11-28",
        },
    )
    try:
        with urlopen(request, timeout=15) as response:
            payload = json.load(response)
    except (OSError, ValueError) as error:
        raise UpdateError(f"无法查询 GitHub Releases: {error}") from error
    if not isinstance(payload, list):
        raise UpdateError("GitHub Releases 响应格式错误")
    return select_latest_release(payload)


def update_available(current_version: str, release: ReleaseInfo) -> bool:
    return parse_version(release.version) > parse_version(current_version)


def checksum_from_manifest(text: str, filename: str) -> str:
    for line in text.splitlines():
        match = re.fullmatch(r"([0-9a-fA-F]{64})\s+\*?(.+)", line.strip())
        if match and Path(match.group(2)).name == filename:
            return match.group(1).lower()
    raise UpdateError(f"SHA256SUMS.sha256 中缺少 {filename}")


def download_text(asset: ReleaseAsset) -> str:
    request = Request(asset.url, headers={"User-Agent": USER_AGENT})
    try:
        with urlopen(request, timeout=30) as response:
            data = response.read(1024 * 1024 + 1)
    except OSError as error:
        raise UpdateError(f"下载校验文件失败: {error}") from error
    if len(data) > 1024 * 1024:
        raise UpdateError("校验文件超过 1 MiB")
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError as error:
        raise UpdateError("校验文件不是有效的 UTF-8 文本") from error


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as file:
        for block in iter(lambda: file.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def download_file(
    asset: ReleaseAsset,
    destination: Path,
    progress: Callable[[int, int], None] = lambda done, total: None,
    cancelled: Callable[[], bool] = lambda: False,
) -> str:
    destination.parent.mkdir(parents=True, exist_ok=True)
    request = Request(
        asset.url,
        headers={"Accept": "application/octet-stream", "User-Agent": USER_AGENT},
    )
    partial = destination.with_suffix(destination.suffix + ".part")
    received = 0
    digest = hashlib.sha256()
    try:
        with urlopen(request, timeout=60) as response:
            total = int(response.headers.get("Content-Length") or asset.size or 0)
            progress(0, total)
            with partial.open("wb") as file:
                while True:
                    if cancelled():
                        raise UpdateCancelled("已取消下载")
                    block = response.read(1024 * 256)
                    if not block:
                        break
                    file.write(block)
                    digest.update(block)
                    received += len(block)
                    progress(received, total)
            if total and received != total:
                raise UpdateError(f"下载大小不符，预期 {total} B，实际 {received} B")
        partial.replace(destination)
    except UpdateCancelled:
        partial.unlink(missing_ok=True)
        raise
    except OSError as error:
        partial.unlink(missing_ok=True)
        raise UpdateError(f"下载更新失败: {error}") from error
    return digest.hexdigest()


def download_release(
    release: ReleaseInfo,
    directory: Path,
    progress: Callable[[int, int], None] = lambda done, total: None,
    cancelled: Callable[[], bool] = lambda: False,
) -> tuple[Path, str]:
    expected = checksum_from_manifest(
        download_text(release.checksums), release.executable.name
    )
    destination = directory / release.executable.name
    destination.unlink(missing_ok=True)
    actual = download_file(
        release.executable, destination, progress=progress, cancelled=cancelled
    )
    if actual.lower() != expected.lower():
        destination.unlink(missing_ok=True)
        raise UpdateError(
            f"更新包 SHA-256 校验失败: 预期 {expected}，实际 {actual}"
        )
    return destination, actual


def wait_for_process_exit(pid: int, timeout: float = 120) -> None:
    if pid <= 0:
        return
    if os.name == "nt":
        synchronize = 0x00100000
        handle = ctypes.windll.kernel32.OpenProcess(synchronize, False, pid)
        if handle:
            try:
                result = ctypes.windll.kernel32.WaitForSingleObject(
                    handle, int(timeout * 1000)
                )
                if result != 0:
                    raise UpdateError("等待旧版本退出超时")
            finally:
                ctypes.windll.kernel32.CloseHandle(handle)
            return
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            os.kill(pid, 0)
        except ProcessLookupError:
            return
        except PermissionError:
            pass
        time.sleep(0.1)
    raise UpdateError("等待旧版本退出超时")


def apply_self_update(
    source: Path,
    target: Path,
    expected_sha256: str,
    parent_pid: int = 0,
    restart: bool = True,
) -> Path:
    source = source.resolve()
    target = target.resolve()
    if not source.is_file() or source == target:
        raise UpdateError("更新文件不存在或与当前程序相同")
    if file_sha256(source) != expected_sha256.lower():
        raise UpdateError("应用更新前 SHA-256 校验失败")

    wait_for_process_exit(parent_pid)
    target.parent.mkdir(parents=True, exist_ok=True)
    backup = target.with_name(target.name + ".backup")
    replacement = target.with_name(f".{target.name}.update-{os.getpid()}")
    try:
        shutil.copy2(source, replacement)
        if file_sha256(replacement) != expected_sha256.lower():
            raise UpdateError("复制后的更新文件校验失败")
        backup.unlink(missing_ok=True)
        os.replace(target, backup)
        try:
            os.replace(replacement, target)
        except OSError:
            os.replace(backup, target)
            raise
        if restart:
            subprocess.Popen([str(target)], cwd=str(target.parent), close_fds=True)
        source.unlink(missing_ok=True)
        return backup
    finally:
        replacement.unlink(missing_ok=True)


def launch_self_update(
    downloaded: Path,
    expected_sha256: str,
    executable: Path = Path(sys.executable),
) -> None:
    if not getattr(sys, "frozen", False):
        raise UpdateError("源码运行模式不能自动替换程序，请使用打包后的 EXE")
    downloaded = downloaded.resolve()
    executable = executable.resolve()
    if file_sha256(downloaded) != expected_sha256.lower():
        raise UpdateError("准备更新前 SHA-256 校验失败")
    helper = Path(tempfile.gettempdir()) / (
        f"LiHua-updater-{os.getpid()}-{int(time.time())}.exe"
    )
    shutil.copy2(executable, helper)
    args = [
        str(helper),
        "--apply-update",
        str(downloaded),
        str(executable),
        str(os.getpid()),
        expected_sha256.lower(),
    ]
    flags = 0
    if os.name == "nt":
        flags = (
            getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
            | getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
        )
    try:
        subprocess.Popen(
            args,
            cwd=str(Path(tempfile.gettempdir())),
            close_fds=True,
            creationflags=flags,
        )
    except OSError:
        helper.unlink(missing_ok=True)
        raise


def handle_self_update_args(argv: list[str]) -> int | None:
    if "--apply-update" not in argv:
        return None
    index = argv.index("--apply-update")
    values = argv[index + 1 :]
    if len(values) != 4:
        return 2
    source, target, pid, checksum = values
    target_path = Path(target)
    try:
        apply_self_update(
            Path(source),
            target_path,
            checksum,
            parent_pid=int(pid),
            restart=True,
        )
        return 0
    except (OSError, ValueError, UpdateError) as error:
        error_file = target_path.with_name("LiHua-update-error.log")
        try:
            error_file.write_text(str(error), encoding="utf-8")
            if target_path.is_file():
                subprocess.Popen(
                    [str(target_path)], cwd=str(target_path.parent), close_fds=True
                )
        except OSError:
            pass
        return 1
