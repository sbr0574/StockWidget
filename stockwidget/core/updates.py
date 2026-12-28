"""更新范围、版本顺序和发布包约定，不依赖 Qt 或网络。"""

from dataclasses import dataclass, field
import hashlib
import json
from pathlib import Path
import platform
import re
import sys


REPOSITORY = "sbr0574/StockWidget"
STABLE = "stable"
DEVELOPMENT = "development"
MAX_PACKAGE_BYTES = 512 * 1024 * 1024
_VERSION = re.compile(r"[vV]?([0-9]{1,5}(?:\.[0-9]{1,5}){0,3})", re.ASCII)


class UpdateError(Exception):
    """只携带可以直接向用户展示的短提示。"""


def version_key(value: str) -> tuple[int, int, int, int]:
    match = _VERSION.fullmatch(value) if isinstance(value, str) else None
    if not match:
        raise ValueError("版本格式无效")
    parts = tuple(int(part) for part in match[1].split("."))
    if max(parts) > 65535:
        raise ValueError("版本号超出范围")
    return parts + (0,) * (4 - len(parts))


def platform_arch_label(system: str | None = None, machine: str | None = None) -> str:
    """返回更新提示使用的系统与架构名称，如 macOS arm64、Windows x64、Linux x64。"""
    sys_name = sys.platform if system is None else system
    mach_name = (platform.machine() if machine is None else machine).lower()
    os_label = (
        "Windows" if sys_name == "win32"
        else "macOS" if sys_name == "darwin"
        else "Linux" if sys_name.startswith("linux")
        else sys_name
    )
    arch_label = {
        "amd64": "x64",
        "x86_64": "x64",
        "x64": "x64",
        "arm64": "arm64",
        "aarch64": "arm64",
    }.get(mach_name, mach_name or "unknown")
    return f"{os_label} {arch_label}"


@dataclass(frozen=True)
class Release:
    tag: str
    source: str
    preview: bool = False

    @property
    def version(self):
        return self.tag.lstrip("vV")

    def newer_than(self, current: str) -> bool:
        return version_key(self.tag) > version_key(current)


def select_release(entries, channel: str, source: str) -> Release | None:
    candidates = []
    for entry in entries:
        if not isinstance(entry, dict) or entry.get("draft"):
            continue
        tag = entry.get("tag_name")
        try:
            version_key(tag)
        except ValueError:
            continue
        preview = bool(entry.get("prerelease"))
        if not preview or channel == DEVELOPMENT:
            candidates.append(Release(tag, source, preview))
    return max(candidates, key=lambda r: (version_key(r.tag), not r.preview), default=None)


def package_name(system: str, machine: str) -> str:
    arch = {"amd64": "x64", "x86_64": "x64", "x64": "x64",
            "arm64": "arm64", "aarch64": "arm64"}.get(machine.lower())
    if arch and system == "win32":
        return f"StockWidget-Windows-{arch}.zip"
    if arch and system == "darwin":
        return f"StockWidget-macOS-{arch}.dmg"
    raise UpdateError("当前系统或架构不支持自动安装，请手动下载。")


@dataclass(frozen=True)
class Package:
    name: str
    size: int
    sha256: str
    manifest: bytes = field(default=b"", repr=False, compare=False)
    signature: bytes = field(default=b"", repr=False, compare=False)

    def check_file(self, path: Path):
        if path.stat().st_size != self.size:
            raise UpdateError("更新包大小不符，请重新下载。")
        with path.open("rb") as file:
            if hashlib.file_digest(file, "sha256").hexdigest() != self.sha256:
                raise UpdateError("更新包校验失败，请重新下载。")


def verify_manifest(body: bytes, signature: bytes, public_key: str, release: Release, name: str) -> Package:
    """先验证原始字节签名，再取出锁定版本、渠道和架构的文件。"""
    from cryptography.exceptions import InvalidSignature
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey

    try:
        key = Ed25519PublicKey.from_public_bytes(bytes.fromhex(public_key))
        key.verify(bytes.fromhex(signature.decode("ascii")), body)
    except (InvalidSignature, ValueError) as exc:
        raise UpdateError("更新清单签名无效，已停止更新。") from exc
    try:
        data = json.loads(body)
        if (data["repository"] != REPOSITORY or data["tag"] != release.tag
                or data["preview"] is not release.preview):
            raise UpdateError("更新清单与所选版本不符。")
        entry = data["files"][name]
        size, digest = entry["size"], entry["sha256"]
        if type(size) is not int or not 0 < size <= MAX_PACKAGE_BYTES or not re.fullmatch("[0-9a-f]{64}", digest):
            raise ValueError()
    except (TypeError, KeyError, ValueError) as exc:
        raise UpdateError("清单中没有适用的更新包。") from exc
    return Package(name, size, digest, body, signature)
