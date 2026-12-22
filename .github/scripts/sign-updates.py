"""本地签名发布清单。私钥只存放在发布者用户目录，永不写入产物目录。"""

import argparse
import hashlib
import json
import os
from pathlib import Path
import sys

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from stockwidget.constants import APP_VERSION, UPDATE_PUBLIC_KEY
from stockwidget.core.updates import MAX_PACKAGE_BYTES, REPOSITORY, is_preview, package_name


KEY_PATH = Path.home() / ".stockwidget-signing" / "release.key"


def generate_key(path: Path):
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    key = Ed25519PrivateKey.generate()
    with os.fdopen(os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600), "wb") as output:
        output.write(key.private_bytes_raw())
    return key.public_key().public_bytes_raw().hex()


def sign(directory, key, public_key, version):
    if key.public_key().public_bytes_raw().hex() != public_key:
        raise ValueError("签名私钥与客户端内置公钥不匹配")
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
    manifest = {"repository": REPOSITORY, "tag": f"v{version}", "preview": is_preview(version), "files": files}
    body = (json.dumps(manifest, indent=2, sort_keys=True) + "\n").encode()
    (directory / "update.json").write_bytes(body)
    (directory / "update.json.sig").write_bytes(key.sign(body).hex().encode())


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    action = parser.add_mutually_exclusive_group(required=True)
    action.add_argument("--generate-key", action="store_true")
    action.add_argument("--directory", type=Path, help="四个已审核、未重新打包的发布文件所在目录")
    args = parser.parse_args()
    if args.generate_key:
        print("公钥", generate_key(KEY_PATH))
    else:
        key = Ed25519PrivateKey.from_private_bytes(KEY_PATH.read_bytes())
        sign(args.directory, key, UPDATE_PUBLIC_KEY, APP_VERSION)
        print(f"已签名 v{APP_VERSION} 更新清单")


if __name__ == "__main__":
    main()
