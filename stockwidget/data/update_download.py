"""按已签名的文件名、长度和摘要下载。每个源拥有独立的续传文件。"""

from collections import deque
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
import time
from urllib.parse import urljoin, urlsplit

import requests

from stockwidget.constants import UPDATE_PUBLIC_KEY
from stockwidget.core.updates import (
    REPOSITORY, Package, Release, UpdateError, verify_manifest, version_key,
)
from stockwidget.data.network_errors import report_request_error
from stockwidget.diagnostics import log_error


SLOW_BYTES_PER_SECOND = 50 * 1024
SPEED_WINDOW = 10
_HOSTS = {"GitHub": "github.com", "Gitee": "gitee.com"}
_CDN = {"GitHub": {"release-assets.githubusercontent.com", "objects.githubusercontent.com"},
        "Gitee": {"foruda.gitee.com"}}


class Cancelled(Exception):
    pass


class _SourceError(UpdateError):
    pass


@dataclass(frozen=True)
class Progress:
    source: str
    received: int
    total: int
    speed: int


class _Speed:
    def __init__(self, offset):
        self.samples = deque([(time.monotonic(), offset)])

    def measure(self, count):
        now = time.monotonic()
        self.samples.append((now, count))
        while len(self.samples) > 2 and self.samples[1][0] <= now - SPEED_WINDOW:
            self.samples.popleft()
        start, previous = self.samples[0]
        elapsed = now - start
        speed = int((count - previous) / max(elapsed, .001))
        return speed, elapsed >= SPEED_WINDOW and speed < SLOW_BYTES_PER_SECOND


def _check_cancel(cancel):
    if cancel.is_set():
        raise Cancelled()


@contextmanager
def _open(source, tag, name, offset=0):
    host = _HOSTS[source]
    url = f"https://{host}/{REPOSITORY}/releases/download/{tag}/{name}"
    headers = {"User-Agent": "StockWidget", "Accept-Encoding": "identity"}
    if offset:
        headers["Range"] = f"bytes={offset}-"
    for _ in range(6):
        parts = urlsplit(url)
        if (parts.scheme != "https" or parts.hostname not in {host, *_CDN[source]}
                or parts.username is not None or parts.port not in (None, 443)):
            raise _SourceError("下载跳转地址不受信任")
        with requests.get(url, headers=headers, timeout=(5, 10), stream=True, allow_redirects=False) as response:
            if response.is_redirect:
                url = urljoin(url, response.headers["Location"])
                continue
            if response.status_code not in (200, 206):
                raise requests.HTTPError(response=response)
            yield response
            return
    raise _SourceError("重定向次数过多")


def _metadata(source, tag, name, cancel):
    _check_cancel(cancel)
    with _open(source, tag, name) as response:
        data = bytearray()
        for chunk in response.iter_content(4096):
            _check_cancel(cancel)
            data.extend(chunk)
            if len(data) > 64 * 1024:
                raise _SourceError("更新清单过大")
        return bytes(data)


def _get_package(release, name, sources, cancel):
    errors = []
    for source in sources:
        try:
            body = _metadata(source, release.tag, "update.json", cancel)
            signature = _metadata(source, release.tag, "update.json.sig", cancel)
            return verify_manifest(body, signature, UPDATE_PUBLIC_KEY, release, name)
        except requests.RequestException as exc:
            reason = report_request_error(f"{source} 更新清单", exc)
            errors.append(f"{source}：{reason}")
        except _SourceError as exc:
            log_error(f"{source} 更新清单响应异常")
            errors.append(f"{source}：{exc}")
    raise UpdateError("无法获取更新清单，请稍后重试或手动下载。\n" + "\n".join(errors))


def _transfer(release, asset, partial, source, cancel, progress, *, switch_on_slow):
    offset = partial.stat().st_size if partial.exists() else 0
    if offset >= asset.size:
        offset = 0
    progress(Progress(source, offset, asset.size, 0))
    with _open(source, release.tag, asset.name, offset) as response:
        if response.status_code == 206:
            expected = f"bytes {offset}-{asset.size - 1}/{asset.size}"
            if response.headers.get("Content-Range") != expected:
                partial.unlink(missing_ok=True)
                raise _SourceError("续传范围不匹配")
        else:
            # Gitee 可能忽略 Range，绝不把整包追加到已有数据后面。
            offset = 0
        length = response.headers.get("Content-Length")
        if length is not None and length != str(asset.size - offset):
            raise _SourceError("下载长度与清单不符")
        count = offset
        meter = _Speed(offset)
        published = time.monotonic()
        with partial.open("ab" if offset else "wb") as file:
            for chunk in response.iter_content(16384):
                _check_cancel(cancel)
                count += len(chunk)
                if count > asset.size:
                    raise _SourceError("下载超出预期大小")
                file.write(chunk)
                speed, slow = meter.measure(count)
                now = time.monotonic()
                if now - published >= .5 or count == asset.size:
                    progress(Progress(source, count, asset.size, speed))
                    published = now
                if switch_on_slow and slow and count < asset.size:
                    raise _SourceError("下载速度持续低于 50 KB/s")
    if count != asset.size:
        raise _SourceError("下载未完成")


def download(release: Release, name: str, directory: Path, cancel, progress) -> tuple[Path, Package]:
    """同一次检查锁定标签。慢速主站可在镜像失败后从原进度继续，仅回退一次。"""
    version_key(release.tag)
    sources = ("GitHub", "Gitee") if release.source == "GitHub" else ("Gitee", "GitHub")
    asset = _get_package(release, name, sources, cancel)
    destination = directory / asset.name
    errors = []
    resume_primary = False
    for index, source in enumerate((*sources, "GitHub")):
        if index == 2 and not resume_primary:
            break
        _check_cancel(cancel)
        partial = directory / f"{source}-{asset.sha256}.part"
        if partial.is_symlink() or (partial.exists() and partial.stat().st_nlink > 1):
            raise UpdateError("更新临时文件不能是链接。")
        try:
            _transfer(release, asset, partial, source, cancel, progress, switch_on_slow=index == 0 and source == "GitHub")
        except requests.RequestException as exc:
            reason = report_request_error(f"{source} 更新包", exc)
            errors.append(f"{source}：{reason}")
        except _SourceError as exc:
            log_error(f"{source} 更新包传输异常")
            errors.append(f"{source}：{exc}")
        else:
            _check_cancel(cancel)
            try:
                asset.check_file(partial)
            except UpdateError:
                partial.unlink(missing_ok=True)
                raise
            partial.replace(destination)
            return destination, asset
        if index == 0 and source == "GitHub":
            resume_primary = partial.is_file() and partial.stat().st_size > 0
    raise UpdateError("更新包下载失败。\n" + "\n".join(errors))
