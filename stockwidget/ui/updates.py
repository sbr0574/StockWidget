"""应用持有的更新任务，设置窗口关闭后仍能继续下载并持久化已校验包。"""

import base64
import json
import os
from pathlib import Path
import re
import tempfile
import threading

from PySide6.QtCore import QObject, QTimer, Signal, Slot
from shiboken6 import isValid

from stockwidget.constants import APP_VERSION, UPDATE_PUBLIC_KEY
from stockwidget.core.config_store import staged_update_dir
from stockwidget.core.updates import Package, Release, STABLE, UpdateError, verify_manifest
from stockwidget.data.update_check import find_release
from stockwidget.data.update_download import Cancelled, download
from stockwidget.diagnostics import log_error
from stockwidget.platform import updater


_STAGED_MANIFEST = "staged.json"
_PARTIAL = re.compile(r"(?:GitHub|Gitee)-[a-f0-9]{64}\.part")
_ARCHIVE = re.compile(r"StockWidget-(?:macOS-(?:arm64|x64)\.dmg|Windows-(?:arm64|x64)\.zip)")


def _check_directory(directory: Path) -> None:
    if directory.is_symlink() or directory.is_junction():
        raise OSError("更新暂存目录不能是链接")


def _staged_record(directory: Path) -> dict | None:
    """旧版本也使用 updates/，仅认领本程序格式的清单和对应平台包。"""
    _check_directory(directory)
    path = directory / _STAGED_MANIFEST
    if path.is_symlink():
        raise OSError("更新清单不能是链接")
    try:
        if not path.is_file() and path.exists():
            raise OSError("更新清单不是普通文件")
        with path.open("rb") as file:
            raw = file.read(192 * 1024 + 1)
        if len(raw) > 192 * 1024:
            raise OSError("更新清单过大")
        data = json.loads(raw)
    except FileNotFoundError:
        return None
    except (ValueError, RecursionError) as exc:
        raise OSError("无法识别更新清单") from exc
    if not (isinstance(data, dict) and data.get("version") in (1, 2)
            and data.get("source") in ("GitHub", "Gitee") and "channel" in data
            and isinstance(data.get("package"), dict) and "sha256" in data["package"]):
        raise OSError("无法识别更新清单")
    return data


def _clear_staged(directory: Path) -> None:
    _clear_partial_downloads(directory)
    try:
        data = _staged_record(directory)
        if data:
            name = data["package"].get("name")
            if isinstance(name, str) and _ARCHIVE.fullmatch(name):
                (directory / name).unlink(missing_ok=True)
            (directory / _STAGED_MANIFEST).unlink(missing_ok=True)
    except OSError:
        log_error("更新暂存文件清理失败")


def _clear_partial_downloads(directory: Path) -> None:
    if directory.is_symlink() or directory.is_junction() or not directory.is_dir():
        return
    for entry in list(directory.glob("*.part")):
        if not _PARTIAL.fullmatch(entry.name) or not entry.is_file() or entry.is_symlink():
            continue
        try:
            entry.unlink(missing_ok=True)
        except OSError:
            log_error("未完成的更新文件清理失败")
            continue


def _save_staged(directory: Path, channel: str, release: Release, package: Package) -> None:
    previous = _staged_record(directory)
    directory.mkdir(parents=True, exist_ok=True)
    payload = {
        "version": 2,
        "manifest": base64.b64encode(package.manifest).decode("ascii"),
        "signature": base64.b64encode(package.signature).decode("ascii"),
        "channel": channel,
        "tag": release.tag,
        "source": release.source,
        "preview": bool(release.preview),
        "package": {
            "name": package.name,
            "size": package.size,
            "sha256": package.sha256,
        },
    }
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w", encoding="utf-8", dir=directory, prefix=".staged-", suffix=".tmp", delete=False
        ) as file:
            temporary = file.name
            json.dump(payload, file, ensure_ascii=False, indent=2)
        os.replace(temporary, directory / _STAGED_MANIFEST)
    finally:
        if temporary and os.path.exists(temporary):
            try:
                os.remove(temporary)
            except OSError:
                log_error("临时更新清单清理失败")
    _clear_partial_downloads(directory)
    old = previous["package"].get("name") if previous else None
    if isinstance(old, str) and old != package.name and _ARCHIVE.fullmatch(old):
        try:
            (directory / old).unlink(missing_ok=True)
        except OSError:
            log_error("旧更新文件清理失败")


def _load_staged(
    directory: Path, channel: str, current_version: str, expected_name: str
) -> tuple[Release, Path, Package] | None:
    """只读检查。是否清理旧文件由主线程确认任务代数后再决定。"""
    try:
        data = _staged_record(directory)
        if data is None:
            return None
        staged_channel = data.get("channel")
        tag = data.get("tag")
        source = data.get("source")
        preview = data.get("preview")
        pkg_data = data.get("package")
        if (
            staged_channel != channel
            or not isinstance(tag, str)
            or not tag
            or not isinstance(source, str)
            or not isinstance(preview, bool)
            or not isinstance(pkg_data, dict)
        ):
            raise ValueError("manifest fields")
        if channel == STABLE and preview:
            raise ValueError("preview on stable")
        name = pkg_data.get("name")
        size = pkg_data.get("size")
        sha256 = pkg_data.get("sha256")
        if (
            name != expected_name
            or type(size) is not int
            or size <= 0
            or not isinstance(sha256, str)
            or len(sha256) != 64
        ):
            raise ValueError("package fields")
        release = Release(tag, source, preview)
        if not release.newer_than(current_version):
            return None
        if data["version"] != 2:
            raise ValueError("unsigned legacy record")
        # 只以发布时签名的原始字节为准。暂存的摘要仅用于检查记录是否一致。
        package = verify_manifest(
            base64.b64decode(data["manifest"], validate=True),
            base64.b64decode(data["signature"], validate=True),
            UPDATE_PUBLIC_KEY, release, expected_name,
        )
        if package.size != size or package.sha256 != sha256:
            raise ValueError("staged package metadata")
        archive = directory / name
        if archive.is_symlink() or not archive.is_file():
            raise ValueError("missing archive")
        package.check_file(archive)
        return release, archive, package
    except (OSError, KeyError, ValueError, TypeError, UpdateError) as exc:
        log_error("暂存更新校验失败")
        raise UpdateError("已下载的更新无法验证，请重新检查并下载更新。") from exc


class UpdateController(QObject):
    changed = Signal()
    manual_result = Signal(object)
    _event = Signal(int, str, object)

    def __init__(self, window, restart, parent=None, *, staging_dir=None):
        super().__init__(parent)
        self._restart = restart
        self._window = window
        self._staging_dir = Path(staging_dir) if staging_dir is not None else None
        self._serial = 0
        self._cancel = threading.Event()
        self._downloaded = None
        self._manual = False
        self._install_on_ready = False
        self._startup_install = False
        self.release = None
        self.progress = None
        self.error = ""
        self.state = "idle"
        self.supported = updater.installation() is not None
        self.channel = window.update_channel
        self.auto_download = window.auto_download_update
        self.auto_install = window.auto_install_update
        self._event.connect(self._receive)
        window.configuration_changed.connect(self.sync)
        self.timer = QTimer(self)
        self.timer.setInterval(24 * 3600 * 1000)
        self.timer.timeout.connect(self._daily_check)
        self.timer.start()

    @property
    def automatic(self) -> bool:
        return self.auto_download

    @property
    def available(self) -> bool:
        return self.release is not None and self.release.newer_than(APP_VERSION)

    @property
    def installing_on_startup(self) -> bool:
        return self.state == "preparing" and self._startup_install

    def _staging_root(self) -> Path:
        return self._staging_dir if self._staging_dir is not None else Path(staged_update_dir())

    def status_dot_level(self) -> str:
        if self.state == "current":
            return "green"
        if self.state == "error":
            return "red"
        return "yellow"

    def _daily_check(self):
        if self.state in ("idle", "current", "available", "error"):
            self.check()

    def _invalidate(self):
        self._serial += 1
        self._cancel.set()
        self._cancel = threading.Event()
        self.progress = None
        self._manual = False
        self.error = ""

    def stop(self):
        self.timer.stop()
        self._invalidate()
        self._install_on_ready = False
        _clear_partial_downloads(self._staging_root())

    def startup(self, *, argv=None):
        """启动时优先检查上次已下载好的更新包；运行时不自动安装。"""
        args = tuple(argv or ())
        if updater.RESTORED in args:
            log_error("程序更新失败，已恢复旧版本")
            _clear_staged(self._staging_root())
            self.check()
            return
        root = self._staging_root()
        if self.supported and (root / _STAGED_MANIFEST).is_file():
            self._invalidate()
            self._downloaded, self.release = None, None
            channel = self.channel

            def restore(_cancel, _progress):
                try:
                    staged = _load_staged(root, channel, APP_VERSION, updater.native_package())
                except UpdateError as exc:
                    return None, str(exc), False
                return staged, "", updater.UPDATED not in args

            self._start("checking", restore, completed="restored")
            return
        self.check()

    def _restored(self, staged, error, allow_install):
        if staged is None:
            _clear_staged(self._staging_root())
            if error:
                self.state, self.error = "error", error
                self.changed.emit()
            else:
                self.state = "idle"
                self.check()
            return
        self.release, path, package = staged
        self._downloaded = (path, package)
        self.state = "ready"
        self.changed.emit()
        if self.auto_download and self.auto_install and allow_install:
            self.install(on_startup=True)

    def sync(self):
        channel = self._window.update_channel
        auto_download = self._window.auto_download_update
        auto_install = self._window.auto_install_update
        channel_changed = channel != self.channel
        dl_changed = auto_download != self.auto_download
        if not channel_changed and not dl_changed and auto_install == self.auto_install:
            return
        self.channel = channel
        self.auto_download = auto_download
        self.auto_install = auto_install
        if channel_changed:
            self._invalidate()
            self._install_on_ready = False
            self.release = None
            self._downloaded = None
            _clear_staged(self._staging_root())
            self.state = "idle"
            self.check()
        elif dl_changed:
            if not auto_download and self.state == "downloading" and not self._install_on_ready:
                self.cancel()
            elif auto_download and self.state in ("available", "error") and self.available and self.supported:
                self.start_download()

    def _start(self, state, operation, *, completed=None):
        serial, cancel = self._serial, self._cancel
        self.state, self.error, self.progress = state, "", None
        self.changed.emit()
        if cancel.is_set():
            return

        def publish(kind, result):
            if not cancel.is_set():
                try:
                    self._event.emit(serial, kind, result)
                    return
                except RuntimeError:
                    if isValid(self):
                        log_error("更新状态发送失败")
            if kind == "preparing":
                updater.abort(result)

        def worker():
            try:
                result = operation(cancel, lambda value: publish("progress", value))
            except Cancelled:
                return
            except UpdateError as exc:
                if not cancel.is_set():
                    log_error("程序更新失败")
                publish("error", str(exc))
            except PermissionError:
                log_error("更新目录不可写")
                publish("error", "目录不可写，请检查权限或手动更新。")
            except Exception:
                log_error("更新任务异常")
                publish("error", {
                    "checking": "检查更新失败，请稍后重试。",
                    "downloading": "下载失败，请检查网络和磁盘空间。",
                    "preparing": "无法准备安装，请检查系统权限和可用空间，或手动更新。",
                }[state])
            else:
                publish(completed or state, result)

        threading.Thread(target=worker, daemon=True, name=f"update-{state}").start()

    def check(self, *, manual=False):
        if manual and self.state == "ready" and self.available:
            self.manual_result.emit((True, self.release.version, ""))
            return
        if self.state in ("checking", "downloading", "preparing", "ready"):
            return
        self._invalidate()
        self._manual = manual
        channel = self.channel

        def query(_cancel, _progress):
            errors = []
            release = find_release(channel, errors=errors)
            if not release:
                raise UpdateError("\n".join(errors) or "未获取到版本信息。")
            return release

        self._start("checking", query)

    def start_download(self, *, install_when_ready=False):
        if not self.supported or not self.available:
            return
        if self.state == "downloading":
            if install_when_ready:
                self._install_on_ready = True
            return
        if self.state not in ("available", "error"):
            return
        self._invalidate()
        self._install_on_ready = bool(install_when_ready)
        release = self.release
        root = self._staging_root()

        def fetch(cancel, progress):
            staged = _staged_record(root)
            root.mkdir(parents=True, exist_ok=True)
            name = updater.native_package()
            if (root / name).exists() and (not staged or staged["package"].get("name") != name):
                raise UpdateError("更新目录已有同名文件，请检查后重试。")
            try:
                return download(release, name, root, cancel, progress)
            except Exception:
                _clear_partial_downloads(root)
                raise

        self._start("downloading", fetch)

    def request_install_when_ready(self):
        if self.state == "ready":
            self.install()
        elif self.state == "downloading":
            self._install_on_ready = True
        elif self.state in ("available", "error"):
            self.start_download(install_when_ready=True)

    def cancel(self):
        if self.state != "downloading":
            return
        self._install_on_ready = False
        self._invalidate()
        _clear_partial_downloads(self._staging_root())
        self.state = "available"
        self.changed.emit()

    def install(self, *, on_startup=False):
        if self.state != "ready" or not self._downloaded:
            return
        self._invalidate()
        self._install_on_ready = False
        self._startup_install = on_startup
        path, package = self._downloaded
        version = self.release.version
        self._start("preparing", lambda cancel, _: updater.prepare(path, package, version, cancel))

    @Slot(int, str, object)
    def _receive(self, serial, kind, result):
        if serial != self._serial:
            if kind == "preparing":
                updater.abort(result)
            return
        if kind == "progress":
            self.progress = result
            self.changed.emit()
            return
        if kind == "restored":
            self._restored(*result)
            return
        if kind == "checking":
            self.release = result
            self.state = "available" if self.available else "current"
            if self.state == "current":
                _clear_staged(self._staging_root())
            was_manual = self._manual
            self._manual = False
            if self.available and self.supported and self.auto_download:
                self.start_download()
            else:
                self.changed.emit()
            if was_manual:
                self.manual_result.emit((self.available, self.release.version, ""))
            return
        if kind == "downloading":
            path, package = result
            try:
                _save_staged(self._staging_root(), self.channel, self.release, package)
            except OSError:
                log_error("更新暂存失败")
            self._downloaded = (path, package)
            self.state = "ready"
            self.changed.emit()
            if self._install_on_ready:
                self._install_on_ready = False
                self.install()
            return
        if kind == "preparing":
            try:
                if self._restart(result):
                    return
                self.error = "无法保存当前设置，已取消重启。"
            except OSError:
                log_error("安装目录写入失败")
                self.error = "无法写入安装目录，已取消重启。"
            updater.abort(result)
            self.state = "ready"
            self.changed.emit()
            return
        if kind == "error":
            was_manual = self._manual
            self._manual = False
            prev_state = self.state
            self._install_on_ready = False
            self.state, self.error = "error", result
            if prev_state == "preparing":
                self._downloaded = None
                _clear_staged(self._staging_root())
            self.changed.emit()
            if was_manual:
                self.manual_result.emit((False, None, self.error))
