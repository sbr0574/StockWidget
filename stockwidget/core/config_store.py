# -*- coding: utf-8 -*-
"""程序数据目录、迁移与原子配置保存（纯 Python，无 Qt 依赖）。"""

from configparser import ConfigParser, Error as IniError
from collections.abc import Callable
from contextlib import ExitStack, closing, contextmanager
import json
import os
from pathlib import Path
import shutil
import sqlite3
import sys
import tempfile
import time

from stockwidget.constants import APP_NAME, CONFIG_FILE, CODE_LIST_FILES, CODES_STATUS_FILE
from stockwidget.diagnostics import log_error

_active_directory = None
_active_cache_root = None
_CACHE_MARKER = ".stockwidget-cache.json"
_LOCATION_FILE = "stockwidget_data_location.json"
INSTALL_LOCATION = "StockWidget.install.ini"
CONFIG_BACKUP = CONFIG_FILE + ".bak"
CLEAR_BACKUP = CONFIG_FILE + ".before-clear"


class ConfigurationReadError(OSError):
    """存在配置但无法可靠读取，必须在启动自动保存前处理。"""


def default_data_directory() -> str:
    if sys.platform == "darwin":
        return os.path.join(os.path.expanduser("~"), "Library", "Application Support", APP_NAME)
    base = os.getenv("APPDATA") if sys.platform == "win32" else None
    return os.path.join(base or os.path.expanduser("~"), APP_NAME)


def program_directory() -> Path:
    compiled = globals().get("__compiled__")
    if compiled is not None:
        if getattr(compiled, "onefile", False):
            return Path(getattr(compiled, "original_argv0", None) or sys.argv[0]).resolve().parent
        return Path(sys.executable).resolve().parent
    return Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parents[2]


def config_paths() -> str:
    return _active_directory or default_data_directory()


def cache_root() -> str:
    """代码表和图表历史共用的根目录。未指定时跟随配置目录。"""
    return _active_cache_root or config_paths()


def data_cache_dir() -> str:
    return os.path.join(cache_root(), "data")


def history_cache_dir() -> str:
    return os.path.join(cache_root(), "cache")


def staged_update_dir() -> str:
    return os.path.join(config_paths(), "updates")


def directory_size_bytes(directory: str | Path) -> int:
    """累加目录下所有常规文件的字节数，忽略符号链接和不可访问项。"""
    root = Path(directory)
    try:
        if not root.is_dir():
            return 0
        entries = list(root.rglob("*"))
    except OSError:
        log_error("无法读取缓存目录")
        return 0
    total = 0
    for entry in entries:
        try:
            if not entry.is_symlink() and entry.is_file():
                total += entry.stat().st_size
        except OSError:
            log_error("无法读取缓存文件大小")
            continue
    return total


def format_byte_size(num_bytes: int) -> str:
    """将字节数格式化为简洁可读的大小文本。"""
    size = max(0, int(num_bytes or 0))
    if size < 1024:
        return f"{size} B"
    if size < 1024 * 1024:
        return f"{size / 1024:.1f} KB"
    if size < 1024 ** 3:
        return f"{size / (1024 * 1024):.1f} MB"
    return f"{size / (1024 ** 3):.2f} GB"


def load_file(file_name: str, fallback: dict | None = None, *, directory: str | None = None) -> dict:
    fallback = {} if fallback is None else fallback
    try:
        with open(os.path.join(directory or config_paths(), file_name), encoding="utf-8") as file:
            data = json.load(file)
            if not isinstance(data, dict):
                log_error("本地数据格式无效")
                return fallback
            return data
    except FileNotFoundError:
        return fallback  # 首次运行时配置和缓存可以不存在。
    except (OSError, ValueError):
        log_error("本地数据读取失败")
        return fallback


def save_file(data: dict, file_name: str, *, directory: str | None = None) -> None:
    """使用独立临时文件原子保存，避免后台线程相互覆盖。"""
    directory = directory or config_paths()
    with _atomic_text(directory, file_name, "utf-8") as file:
        json.dump(data, file, ensure_ascii=False, indent=2)


@contextmanager
def _atomic_text(directory, file_name, encoding):
    os.makedirs(directory, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding=encoding, dir=directory,
                                         prefix=".stockwidget-", suffix=".tmp", delete=False) as file:
            temporary = file.name
            yield file
        os.replace(temporary, os.path.join(directory, file_name))
    finally:
        if temporary and os.path.exists(temporary):
            os.remove(temporary)


def _probe_directory(directory: Path):
    directory.mkdir(parents=True, exist_ok=True)
    paths = []
    try:
        for _ in range(2):
            descriptor, path = tempfile.mkstemp(prefix=".stockwidget-probe-", dir=directory)
            os.close(descriptor)
            paths.append(Path(path))
        os.replace(*paths)
    finally:
        for path in paths:
            path.unlink(missing_ok=True)


def _location_directories():
    return tuple(dict.fromkeys((Path(default_data_directory()), program_directory())))


def _installed_paths():
    """安装版使用自己的 UTF-16 位置记录，更新 ZIP 只替换发行清单中的程序文件。"""
    path = program_directory() / INSTALL_LOCATION
    if sys.platform != "win32" or not os.path.lexists(path):
        return None
    try:
        if path.is_symlink() or not path.is_file():
            raise ValueError("无效的安装位置记录")
        ini = ConfigParser(interpolation=None)
        with path.open(encoding="utf-16") as stream:
            ini.read_file(stream)
        target = Path(ini["StockWidget"]["Configuration"])
        cache = ini["StockWidget"]["Cache"]
        if not target.is_absolute() or (cache and not Path(cache).is_absolute()):
            raise ValueError("安装目录记录必须使用绝对路径")
        return target.resolve(), Path(cache).resolve() if cache else None
    except (OSError, ValueError, IniError, KeyError) as error:
        raise ConfigurationReadError(path) from error


def _save_location(directory: Path, cache: Path | None = None):
    if _installed_paths() is not None:
        with _atomic_text(program_directory(), INSTALL_LOCATION, "utf-16") as stream:
            stream.write(f"[StockWidget]\nConfiguration={directory}\nCache={cache if cache and cache != directory else ''}\n")
        return
    data = {"version": 1, "directory": str(directory), "portable": directory == program_directory()}
    if cache and cache != directory:
        data["cache_directory"] = str(cache)
    locations = _location_directories() if sys.platform == "win32" else (Path(default_data_directory()),)
    for root in locations:
        try:
            save_file(data, _LOCATION_FILE, directory=str(root))
            return
        except OSError:
            log_error("数据目录位置保存失败")
            continue
    locations_label = "默认目录或程序目录" if sys.platform == "win32" else "默认数据目录"
    raise OSError(f"无法保存数据目录选择，请检查{locations_label}的写入权限")


def activate_data_directory() -> dict | None:
    """启动时确定本次会话的目录；运行过程中不随权限变化切换。"""
    global _active_directory, _active_cache_root
    _active_cache_root = None
    default = Path(default_data_directory())
    locations = []
    # 兼容旧版写入程序目录的位置记录，保留既有目录选择。
    for root in _location_directories():
        path = root / _LOCATION_FILE
        data = load_file(_LOCATION_FILE, directory=str(root))
        if data.get("version") != 1 or not isinstance(data.get("directory"), str) or not data["directory"].strip():
            continue
        try:
            target = program_directory() if data.get("portable") else Path(data["directory"]).expanduser()
            if not target.is_absolute():
                continue
            target = target.resolve()
            raw = data.get("cache_directory")
            cache = Path(raw) if isinstance(raw, str) and raw and Path(raw).is_absolute() else None
            locations.append((path.stat().st_mtime_ns, target, cache))
        except (OSError, ValueError):
            log_error("数据目录位置读取失败")
            continue
    _, selected, cache = max(locations, key=lambda item: item[0], default=(0, default, None))
    installed = _installed_paths()
    if installed:
        selected, cache = installed
        if cache and cache != selected and not os.path.lexists(cache / _CACHE_MARKER):
            try:
                save_file({"version": 1}, _CACHE_MARKER, directory=str(cache))
            except OSError:
                log_error("无法登记独立行情缓存目录")
    if cache and cache != selected:
        _active_cache_root = str(cache)
    if sys.platform == "win32" and selected == default and not installed:
        try:
            _probe_directory(default)
        except OSError:
            log_error("默认数据目录不可写")
            fallback = program_directory()
            try:
                _probe_directory(fallback)
            except OSError:
                log_error("备用数据目录不可写")
            else:
                _active_directory = str(fallback)
                config = None if os.path.lexists(fallback / CONFIG_FILE) else _read_configuration(default)
                try:
                    if config is not None and os.path.lexists(default / CONFIG_FILE):
                        save_file(config, CONFIG_FILE, directory=str(fallback))
                    _save_location(fallback, cache)
                except OSError:
                    log_error("备用配置保存失败")
                return config
    _active_directory = str(selected)
    return None


def _copy_managed_data(source: Path, stage: Path, names):
    for name in names:
        path = source / name
        if not path.exists():
            continue
        if not path.is_dir() or any(item.is_symlink() or item.is_junction() for item in (path, *path.rglob("*"))):
            raise OSError("数据目录包含链接或无效文件夹，请先检查目录内容")
        if name == "cache":
            _stage_history(path, stage / name)
        else:
            shutil.copytree(path, stage / name, dirs_exist_ok=True)


def _backup_destination(target, folders, *, config):
    names = (*folders, CONFIG_FILE) if config else folders
    if not any(os.path.lexists(target / name) for name in names):
        return
    known_config = (target / CONFIG_FILE).is_file() and not (target / CONFIG_FILE).is_symlink()
    known_cache = load_file(_CACHE_MARKER, directory=str(target)) == {"version": 1}
    if not known_config and (not known_cache or (config and os.path.lexists(target / CONFIG_FILE))):
        raise OSError("目标目录已有同名数据文件，请选择其他文件夹")
    backup = target / ("previous-data-" + str(time.time_ns()))
    backup.mkdir()
    if config and known_config:
        shutil.copy2(target / CONFIG_FILE, backup / CONFIG_FILE)
    _copy_managed_data(target, backup, folders)


def prepare_data_directory(
    directory: str, config: dict | Callable[[], dict], *, cache_directory: str | None = None, run_copy=None,
) -> dict:
    """配置与缓存可分别迁移。最后写入位置记录，任一步失败时同时回滚两个目标。"""
    source, target = Path(config_paths()).resolve(), Path(directory).expanduser().resolve()
    old_cache = Path(cache_root()).resolve()
    new_cache = Path(cache_directory).expanduser().resolve() if cache_directory else target
    roots = {source, target, old_cache, new_cache}
    for root in roots:
        for other in roots - {root}:
            if ((root in (source, old_cache) and root.is_relative_to(other) and other not in (source, old_cache))
                    or any(other.is_relative_to(root / name) for name in ("data", "cache", "assets", "updates", "logs"))):
                raise OSError("所选目录与现有数据互相包含，请选择独立文件夹")
    with ExitStack() as stack:
        def copy_files():
            # 此阶段只处理磁盘文件。运行器须等待它完成，才可在调用线程提交配置及位置记录。
            for root in dict.fromkeys((target, new_cache)):
                moving_config = root == target and target != source
                moving_cache = root == new_cache and new_cache != old_cache
                if not moving_config and not moving_cache:
                    continue
                _probe_directory(root)
                temp = Path(stack.enter_context(tempfile.TemporaryDirectory(prefix=".stockwidget-relocate-", dir=root)))
                stage = temp / "files"
                stage.mkdir()
                folders = []
                if moving_config:
                    folders.append("assets")
                    _copy_managed_data(source, stage, ["assets"])
                if moving_cache:
                    folders.extend(("data", "cache"))
                    _copy_managed_data(old_cache, stage, ("data", "cache"))
                    if root != target:
                        save_file({"version": 1}, _CACHE_MARKER, directory=str(stage))
                for path in stage.rglob("*"):
                    path.chmod(path.stat().st_mode | (0o700 if path.is_dir() else 0o200))
                _backup_destination(root, folders, config=moving_config)
                stack.enter_context(_install_migration(stage, root, temp / "rollback", replace_history=moving_cache))

        if run_copy is None:
            copy_files()
        else:
            run_copy(copy_files)
        # 后台复制期间仍可编辑设置。只在此处读取 Qt 持有的最新配置。
        snapshot = dict(config() if callable(config) else config)
        if target != source:
            temp = Path(stack.enter_context(tempfile.TemporaryDirectory(prefix=".stockwidget-config-", dir=target)))
            stage = temp / "files"
            icon = snapshot.get("custom_icon_path")
            if isinstance(icon, str) and Path(icon).is_file():
                destination = stage / "assets" / ("custom-icon" + Path(icon).suffix)
                destination.parent.mkdir(parents=True)
                shutil.copy2(icon, destination)
                snapshot["custom_icon_path"] = str(target / destination.relative_to(stage))
            save_file(snapshot, CONFIG_FILE, directory=str(stage))
            stack.enter_context(_install_migration(stage, target, temp / "rollback"))
        else:
            save_file(snapshot, CONFIG_FILE, directory=str(target))
        _save_location(target, new_cache)
    return snapshot


def _read_configuration(directory):
    path = Path(directory) / CONFIG_FILE
    try:
        with open(path, encoding="utf-8") as file:
            config = json.load(file)
        if not isinstance(config, dict):
            raise ValueError("配置不是 JSON 对象")
        watchlist = config.get("watchlist", {})
        if not isinstance(watchlist, dict) or any(
                not key.strip() or not isinstance(entry, dict) for key, entry in watchlist.items()):
            raise ValueError("自选列表格式无效")
        return config
    except FileNotFoundError as error:
        if not os.path.lexists(path):
            return {}
        raise ConfigurationReadError(path) from error
    except (OSError, ValueError, RecursionError) as error:
        raise ConfigurationReadError(path) from error


def load_startup_configuration() -> dict:
    """只在成功读入后备份一次，避免后续自动保存将本次启动前的快照冲掉。"""
    config = activate_data_directory()
    if config is None:
        config = initialize_data_directory()
    if config:
        try:
            save_file(config, CONFIG_BACKUP)
        except OSError:
            log_error("配置备份失败")
    return config


def _stage_history(source: Path, target: Path):
    """SQLite 用一致性快照复制，包括 WAL 中已提交的数据。"""
    if not source.is_dir():
        return
    target.mkdir(parents=True, exist_ok=True)
    snapshot_complete = False
    sidecars = {"history.sqlite3-journal", "history.sqlite3-wal", "history.sqlite3-shm"}
    # 先复制数据库：只有快照成功，才可省略已包含在快照中的 SQLite 辅助文件。
    for path in sorted(source.iterdir(), key=lambda item: item.name != "history.sqlite3"):
        destination = target / path.name
        if os.path.lexists(destination) or snapshot_complete and path.name in sidecars:
            continue
        if path.name == "history.sqlite3":
            deadline = time.monotonic() + 2

            def progress(status, remaining, total):
                if time.monotonic() > deadline:
                    raise OSError("历史缓存正在使用，请稍后重试")

            try:
                with closing(sqlite3.connect(path.resolve().as_uri() + "?mode=ro", uri=True, timeout=.25)) as db, \
                        closing(sqlite3.connect(destination)) as copy:
                    db.backup(copy, pages=128, progress=progress, sleep=.01)
            except sqlite3.Error as error:
                log_error("历史数据库快照失败")
                if getattr(error, "sqlite_errorcode", None) not in {sqlite3.SQLITE_CORRUPT, sqlite3.SQLITE_NOTADB}:
                    raise OSError("无法复制历史缓存") from error
                shutil.copy2(path, destination)
            else:
                snapshot_complete = True
        elif path.is_symlink() or path.is_file():
            shutil.copy2(path, destination, follow_symlinks=False)
        elif path.is_dir():
            shutil.copytree(path, destination, symlinks=True)


def _stage_directory(source, target):
    def ignore(directory, names):
        return {"cache"} if Path(directory) == source and (source / "cache").is_dir() else set()
    shutil.copytree(source, target, dirs_exist_ok=True, symlinks=True, ignore=ignore)
    _stage_history(source / "cache", target / "cache")
    # 旧 home 中的根目录代码文件在本次迁移内归一到 data/，保留原件。
    data = target / "data"
    if not data.is_symlink():
        for name in (*CODE_LIST_FILES, CODES_STATUS_FILE):
            if (source / name).is_file() and not os.path.lexists(data / name):
                if data.exists() and not data.is_dir():
                    raise OSError("无法保存迁移后的市场代码目录")
                data.mkdir(exist_ok=True)
                shutil.copy2(source / name, data / name)
    _rewrite_legacy_links(source, target)


def _rewrite_legacy_links(source, stage):
    """内部链接映射到迁移副本，外部链接保留旧位置下的原目标。"""
    resolved_source = source.resolve()
    for path in stage.rglob("*"):
        if path.is_symlink():
            link = Path(os.readlink(path))
            original = source / path.relative_to(stage)
            target = Path(os.path.abspath(original.parent.resolve() / link))
            if target.is_relative_to(source):
                replacement = os.path.relpath(stage / target.relative_to(source), path.parent)
            elif target.is_relative_to(resolved_source):
                replacement = os.path.relpath(stage / target.relative_to(resolved_source), path.parent)
            elif not link.is_absolute():
                replacement = str(target)
            else:
                continue
            path.unlink()
            path.symlink_to(replacement)


@contextmanager
def _install_migration(stage, root, backups, *, replace_history=False):
    """完成所有文件准备后安装；落盘失败时恢复原目标文件。"""
    changed = []
    created = []
    try:
        boundary = root.resolve()
        if replace_history:
            relative = Path("cache", "history.sqlite3")
            database = root / relative
            if not database.parent.resolve().is_relative_to(boundary):
                raise OSError("目标历史缓存目录无效")
            if any(os.path.lexists(str(database) + suffix) for suffix in ("-wal", "-shm", "-journal")):
                raise OSError("目标历史缓存正在使用，请稍后重试")
            if database.is_file() and not (stage / relative).exists():
                # 源缓存已清空。目标旧库已经备份，再移入回滚区，防止重启后重新出现。
                backup = backups / relative
                backup.parent.mkdir(parents=True, exist_ok=True)
                os.replace(database, backup)
                changed.append((database, backup))
        for path in sorted(stage.rglob("*")):
            destination = root / path.relative_to(stage)
            if not destination.parent.resolve().is_relative_to(boundary):
                raise OSError("迁移目标超出程序数据目录，已保留旧目录")
            if path.is_dir() and not path.is_symlink():
                if not destination.exists():
                    destination.mkdir()
                    created.append(destination)
                elif not destination.is_dir() or destination.is_symlink() or destination.is_junction():
                    raise OSError("目标目录包含链接或同名文件")
                continue
            if destination.name == "history.sqlite3" and any(
                    Path(str(destination) + suffix).exists() for suffix in ("-wal", "-shm", "-journal")):
                raise OSError("目标历史缓存正在使用，请稍后重试")
            destination.parent.mkdir(parents=True, exist_ok=True)
            backup = backups / path.relative_to(stage)
            existed = os.path.lexists(destination)
            if existed:
                if destination.is_dir() and not destination.is_symlink():
                    raise OSError("目标目录有同名文件夹")
                backup.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(destination, backup, follow_symlinks=False)
            os.replace(path, destination)
            changed.append((destination, backup if existed else None))
        yield
    except Exception:
        for destination, backup in reversed(changed):
            if backup is not None:
                os.replace(backup, destination)
            else:
                destination.unlink(missing_ok=True)
        for path in reversed(created):
            try:
                path.rmdir()
            except OSError:
                log_error("迁移回滚时保留非空目录")
        raise


def initialize_data_directory() -> dict:
    """只迁移能识别为旧版应用数据的 macOS 目录，保留同名项目和外部链接。"""
    root = Path(config_paths())
    if sys.platform != "darwin":
        return _read_configuration(root)
    legacy = Path(os.path.expanduser("~")) / APP_NAME
    if legacy == root or not os.path.lexists(legacy):
        return _read_configuration(root)
    if legacy.is_symlink():
        config = _read_configuration(root)
        if config and legacy.resolve() == root.resolve():
            legacy.unlink()
        return config
    marker = legacy / CONFIG_FILE
    project_markers = (".git", ".hg", ".svn", "main.py", "pyproject.toml", "package.json", "stockwidget/__init__.py")
    if (not legacy.is_dir() or marker.is_symlink() or not marker.is_file()
            or any(os.path.lexists(legacy / name) for name in project_markers)):
        return _read_configuration(root)
    try:
        old_config = _read_configuration(legacy)
    except ConfigurationReadError:
        if os.path.lexists(root / CONFIG_FILE):
            log_error("旧目录配置不可读，已保留原目录")
            return _read_configuration(root)
        raise
    if not ({"watchlist", "custom_icon_path", "visible_metrics", "refresh_seconds", "app_icon"} & old_config.keys()):
        return _read_configuration(root)
    if legacy.resolve() in root.resolve().parents or root.resolve() in legacy.resolve().parents:
        raise OSError("旧目录与默认目录互相包含")
    source = root if os.path.lexists(root / CONFIG_FILE) else legacy
    config = _read_configuration(root) if source == root else old_config
    root.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".stockwidget-migrate-", dir=root) as temporary:
        stage = Path(temporary) / "files"
        stage.mkdir()
        if source == legacy:
            _stage_directory(legacy, stage)
            migrated = root
        else:
            # 新配置优先；完整保留旧目录，即使有额外文件也不会在清理时丢失。
            backup = "legacy_backup"
            suffix = 1
            while os.path.lexists(root / backup):
                backup = f"legacy_backup_{suffix}"
                suffix += 1
            _stage_directory(legacy, stage / backup)
            migrated = root / backup
        icon = config.get("custom_icon_path")
        if isinstance(icon, str) and icon.startswith(str(legacy) + os.sep):
            config["custom_icon_path"] = str(migrated / Path(icon).relative_to(legacy))
        save_file(config, CONFIG_FILE, directory=str(stage))
        with _install_migration(stage, root, Path(temporary) / "backups"):
            if _read_configuration(root) != config:
                raise OSError("迁移配置校验失败")
    shutil.rmtree(legacy)
    return config
