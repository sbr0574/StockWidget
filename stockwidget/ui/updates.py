"""应用持有的更新任务，设置窗口关闭后仍能继续下载。"""

from pathlib import Path
import tempfile
import threading

from PySide6.QtCore import QObject, QTimer, Signal, Slot

from stockwidget.constants import APP_VERSION
from stockwidget.core.updates import UpdateError
from stockwidget.data.update_check import find_release
from stockwidget.data.update_download import Cancelled, download
from stockwidget.platform import updater


class UpdateController(QObject):
    changed = Signal()
    manual_result = Signal(object)
    _event = Signal(int, str, object)

    def __init__(self, window, restart, parent=None):
        super().__init__(parent)
        self._restart = restart
        self._window = window
        self._serial = 0
        self._cancel = threading.Event()
        self._directory = None
        self._downloaded = None
        self._manual = False
        self.release = None
        self.progress = None
        self.error = ""
        self.state = "idle"
        self.supported = updater.installation() is not None
        self.channel = window.update_channel
        self.automatic = window.auto_update
        self._event.connect(self._receive)
        window.configuration_changed.connect(self.sync)
        self.timer = QTimer(self)
        self.timer.setInterval(24 * 3600 * 1000)
        self.timer.timeout.connect(self._daily_check)
        self.timer.start()

    @property
    def available(self):
        return self.release is not None and self.release.newer_than(APP_VERSION)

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
        self._clear_package()

    def _clear_package(self):
        if self._directory is not None:
            self._directory.cleanup()
        self._directory = self._downloaded = None

    def sync(self):
        channel, enabled = self._window.update_channel, self._window.auto_update
        changed = channel != self.channel
        if not changed and self.automatic == enabled:
            return
        self.channel, self.automatic = channel, enabled
        if changed:
            self._invalidate()
            self.release = None
            self._clear_package()
            self.state = "idle"
            self.check()
        elif not enabled and self.state == "downloading":
            self.cancel()
        elif enabled and self.state in ("available", "error") and self.available:
            self.start_download()

    def _start(self, state, operation):
        self.state, self.error, self.progress = state, "", None
        self.changed.emit()
        serial, cancel = self._serial, self._cancel

        def publish(kind, result):
            if not cancel.is_set():
                try:
                    self._event.emit(serial, kind, result)
                    return
                except RuntimeError:
                    pass
            if kind == "preparing":
                updater.abort(result)
            elif kind == "downloading":
                result[0].cleanup()

        def worker():
            try:
                result = operation(cancel, lambda value: publish("progress", value))
            except Cancelled:
                return
            except UpdateError as exc:
                publish("error", str(exc))
            except PermissionError:
                publish("error", "目录不可写，请检查权限或手动更新。")
            except Exception:
                publish("error", {
                    "checking": "检查更新失败，请稍后重试。",
                    "downloading": "下载失败，请检查网络和磁盘空间。",
                    "preparing": "无法准备安装，请检查系统权限和可用空间，或手动更新。",
                }[state])
            else:
                publish(state, result)

        threading.Thread(target=worker, daemon=True, name=f"update-{state}").start()

    def check(self, *, manual=False):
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

    def start_download(self):
        if not self.supported or not self.available or self.state not in ("available", "error"):
            return
        self._invalidate()
        release = self.release

        def fetch(cancel, progress):
            directory = tempfile.TemporaryDirectory(prefix="stockwidget-download-", ignore_cleanup_errors=True)
            try:
                path, package = download(release, updater.native_package(), Path(directory.name), cancel, progress)
                return directory, (path, package)
            except Exception:
                directory.cleanup()
                raise

        self._start("downloading", fetch)

    def cancel(self):
        if self.state != "downloading":
            return
        self._invalidate()
        self.state = "available"
        self.changed.emit()

    def install(self):
        if self.state != "ready" or not self._downloaded:
            return
        self._invalidate()
        path, package = self._downloaded
        version = self.release.version
        self._start("preparing", lambda cancel, _: updater.prepare(path, package, version, cancel))

    @Slot(int, str, object)
    def _receive(self, serial, kind, result):
        if serial != self._serial:
            if kind == "preparing":
                updater.abort(result)
            elif kind == "downloading":
                result[0].cleanup()
            return
        if kind == "progress":
            self.progress = result
        elif kind == "checking":
            self.release = result
            self.state = "available" if self.available else "current"
            if self.available and self.supported and self.automatic:
                self.start_download()
                return
        elif kind == "downloading":
            self._directory, self._downloaded = result
            self.state = "ready"
        elif kind == "preparing":
            try:
                if self._restart(result):
                    return
                self.error = "无法保存当前设置，已取消重启。"
            except OSError:
                self.error = "无法写入安装目录，已取消重启。"
            updater.abort(result)
            self.state = "ready"
        elif kind == "error":
            self.state, self.error = "error", result
            self._clear_package()
        self.changed.emit()
        if self._manual and kind in ("checking", "error"):
            self._manual = False
            if not self.supported:
                latest = self.release.version if kind == "checking" else None
                self.manual_result.emit((self.available and latest is not None, latest, self.error))
