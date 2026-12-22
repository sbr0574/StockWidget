"""使用 GitHub Actions 环境密钥或本机私钥签名更新清单，校验两站发布包。"""

import argparse
import base64
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile
import threading

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from stockwidget.constants import APP_VERSION, UPDATE_PUBLIC_KEY
from stockwidget.core.updates import (
    MAX_PACKAGE_BYTES, REPOSITORY, Release, UpdateError, is_preview, package_name, verify_manifest,
)


KEY_PATH = Path.home() / ".stockwidget-signing" / "release.key"


def generate_key(path: Path):
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    key = Ed25519PrivateKey.generate()
    with os.fdopen(os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600), "wb") as output:
        output.write(key.private_bytes_raw())
    return key.public_key().public_bytes_raw().hex()


def github_signing_key():
    """只接受指定仓库的发行标签和手动发布分支，缺少 Secret 时禁止读取本地密钥。"""
    encoded = os.environ.pop("STOCKWIDGET_UPDATE_PRIVATE_KEY", "")
    if os.environ.get("GITHUB_REPOSITORY") != REPOSITORY:
        raise SystemExit("签名仓库与客户端更新源不匹配")
    ref = os.environ.get("GITHUB_REF")
    if ref not in ("refs/heads/main", "refs/heads/dev", f"refs/tags/v{APP_VERSION}"):
        raise SystemExit(f"签名仅允许 main、dev 或与 APP_VERSION 一致的标签 v{APP_VERSION}")
    if not encoded:
        raise SystemExit("update-signing 环境缺少 STOCKWIDGET_UPDATE_PRIVATE_KEY")
    try:
        return Ed25519PrivateKey.from_private_bytes(base64.b64decode(encoded, validate=True))
    except ValueError:
        raise SystemExit("签名密钥格式错误，请使用 32 字节 Ed25519 私钥的 Base64 编码") from None


def sign(directory, key, public_key, version, prerelease=False):
    if key.public_key().public_bytes_raw().hex() != public_key:
        raise ValueError("签名私钥与客户端内置公钥不匹配")
    release = Release(f"v{version}", "GitHub", is_preview(version) or prerelease)
    files = {}
    for system in ("win32", "darwin"):
        for arch in ("x64", "arm64"):
            name = package_name(system, arch)
            path = directory / name
            size = path.stat().st_size
            if not 0 < size <= MAX_PACKAGE_BYTES:
                raise ValueError(f"发布包大小无效：{name}")
            with path.open("rb") as file:
                digest = hashlib.file_digest(file, "sha256").hexdigest()
            files[name] = {"size": size, "sha256": digest}
    manifest = {"repository": REPOSITORY, "tag": release.tag, "preview": release.preview, "files": files}
    body = (json.dumps(manifest, indent=2, sort_keys=True) + "\n").encode()
    signature = key.sign(body).hex().encode()
    for name in files:
        verify_manifest(body, signature, public_key, release, name).check_file(directory / name)
    (directory / "update.json").write_bytes(body)
    (directory / "update.json.sig").write_bytes(signature)


def verify_published(prerelease):
    """独立检查两站，验收时禁用客户端自动切源，防止漏掉单站缺失的附件。"""
    import requests

    from stockwidget.data.update_download import _metadata, _transfer
    from stockwidget.data.network_errors import request_error_message

    cancel = threading.Event()
    failures = []
    expected = None
    for source in ("GitHub", "Gitee"):
        release = Release(f"v{APP_VERSION}", source, prerelease or is_preview(APP_VERSION))
        try:
            body = _metadata(source, release.tag, "update.json", cancel)
            signature = _metadata(source, release.tag, "update.json.sig", cancel)
            if expected is not None and body != expected:
                raise UpdateError("两站清单不一致，请检查发布包。")
            expected = body
            for system in ("win32", "darwin"):
                for arch in ("x64", "arm64"):
                    name = package_name(system, arch)
                    asset = verify_manifest(body, signature, UPDATE_PUBLIC_KEY, release, name)
                    with tempfile.TemporaryDirectory() as directory:
                        target = Path(directory) / name
                        _transfer(release, asset, target, source, cancel, lambda _: None, switch_on_slow=False)
                        asset.check_file(target)
                        print(source, name, "校验通过")
        except requests.RequestException as exc:
            failures.append(f"{source}：{request_error_message(exc)}")
        except UpdateError as exc:
            failures.append(f"{source}：{exc}")
    if failures:
        raise SystemExit("\n".join(failures))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    action = parser.add_mutually_exclusive_group(required=True)
    action.add_argument("--generate-key", action="store_true")
    action.add_argument("--directory", type=Path, help="四个已审核、未重新打包的发布文件所在目录")
    action.add_argument("--verify-published", action="store_true", help="逐一下载两站四个更新包并校验，约 350 MB")
    parser.add_argument("--prerelease", action="store_true", help="纯数字版本标为预发布时使用")
    parser.add_argument("--github-actions", action="store_true", help="从 update-signing 环境读取签名密钥")
    args = parser.parse_args()
    if args.github_actions and args.directory is None:
        parser.error("--github-actions 仅适用于 --directory")
    if args.generate_key:
        print("公钥", generate_key(KEY_PATH))
    elif args.verify_published:
        verify_published(args.prerelease)
    else:
        try:
            if args.github_actions:
                key = github_signing_key()
            else:
                key = Ed25519PrivateKey.from_private_bytes(KEY_PATH.read_bytes())
            sign(args.directory, key, UPDATE_PUBLIC_KEY, APP_VERSION, args.prerelease)
        except (OSError, ValueError, UpdateError) as exc:
            raise SystemExit(f"更新清单签名失败：{exc}") from None
        print(f"已签名并校验 v{APP_VERSION} 更新清单")


if __name__ == "__main__":
    main()
