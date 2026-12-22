import json
from pathlib import Path
import runpy
import tempfile
import unittest
from unittest.mock import Mock, patch

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

import package
from stockwidget.core.updates import (
    DEVELOPMENT, STABLE, Release, UpdateError, package_name, select_release, verify_manifest, version_key,
)
from stockwidget.data.update_check import find_release

SIGN = runpy.run_path(str(Path(__file__).resolve().parents[2] / ".github/scripts/sign-updates.py"))


class ReleaseTests(unittest.TestCase):
    def test_version_order_and_rejection(self):
        self.assertEqual(version_key("v2.2"), version_key("2.2.0.0"))
        versions = ["2.2", "2.2.0.1", "2.3-dev.1", "2.3-alpha", "2.3-beta.2", "2.3-beta10", "2.3-rc1", "2.3"]
        self.assertEqual(sorted(reversed(versions), key=version_key), versions)
        for invalid in ("", None, "latest", "v2.2/other", "v1.x", "1.2.3.4.5", "65536", "v2.2\n"):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                version_key(invalid)

    def test_channel_filters_drafts_and_previews(self):
        entries = [{"tag_name": "v2.3.1", "prerelease": True},
                   {"tag_name": "v2.3"}, {"tag_name": "v2.4-beta.1"},
                   {"tag_name": "v3", "draft": True}, {"tag_name": "../../v5"}]
        self.assertEqual(select_release(entries, STABLE, "GitHub").version, "2.3")
        newer = select_release(entries, DEVELOPMENT, "GitHub")
        self.assertTrue(newer.preview)
        self.assertEqual(newer.version, "2.4-beta.1")
        self.assertFalse(newer.newer_than("2.4"))
        self.assertTrue(newer.newer_than("2.3.9"))
        self.assertTrue(Release("v2.4", "GitHub").newer_than("2.4-rc1"))

    def test_dev_query_keeps_channel_on_fallback(self):
        response = Mock(status_code=200)
        response.json.return_value = [{"tag_name": "v2.3.1-dev.2", "prerelease": True}]
        with patch("stockwidget.data.update_check.requests.get",
                   side_effect=[Mock(status_code=503), response]) as get:
            release = find_release(DEVELOPMENT)
        self.assertEqual(release.source, "Gitee")
        for call in get.call_args_list:
            self.assertIn("/releases?", call.args[0])

    def test_native_versions_use_digits(self):
        command = package.build_nuitka_command(system="win32", app_name="StockWidget", app_version="2.3-beta.1")
        self.assertIn("--file-version=2.3", command)

    def test_package_names(self):
        self.assertEqual(package_name("win32", "AMD64"), "StockWidget-Windows-x64.zip")
        self.assertEqual(package_name("darwin", "aarch64"), "StockWidget-macOS-arm64.dmg")
        for system, machine in (("win32", "x86"), ("linux", "x64")):
            with self.assertRaises(UpdateError):
                package_name(system, machine)

    def test_signed_manifest_binds_version_channel_and_file(self):
        root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        private = root / "signing.key"
        public = SIGN["generate_key"](private)
        with self.assertRaises(FileExistsError):
            SIGN["generate_key"](private)
        key = Ed25519PrivateKey.from_private_bytes(private.read_bytes())
        for os_name in ("win32", "darwin"):
            for arch in ("x64", "arm64"):
                (root / package_name(os_name, arch)).write_bytes(arch.encode())
        SIGN["sign"](root, key, public, "2.3-beta.1")
        body = (root / "update.json").read_bytes()
        sig = (root / "update.json.sig").read_bytes()
        name = package_name("darwin", "arm64")
        good = Release("v2.3-beta.1", "Gitee", True)
        asset = verify_manifest(body, sig, public, good, name)
        asset.check_file(root / name)
        (root / name).write_bytes(b"WRONG")
        with self.assertRaises(UpdateError):
            asset.check_file(root / name)
        for content, signature, release in ((body + b" ", sig, good), (body, b"invalid", good),
                                             (body, sig, Release(good.tag, "Gitee")),
                                             (body, sig, Release("v2.4", "GitHub"))):
            with self.assertRaises(UpdateError):
                verify_manifest(content, signature, public, release, name)
        invalid = json.loads(body)
        invalid["files"][name]["size"] = -1
        data = json.dumps(invalid).encode()
        with self.assertRaises(UpdateError):
            verify_manifest(data, key.sign(data).hex().encode(), public, good, name)

    def test_release_audit_downloads_both_sites_and_rejects_different_manifests(self):
        root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        key = Ed25519PrivateKey.generate()
        public = key.public_key().public_bytes_raw().hex()
        for system in ("darwin", "win32"):
            for arch in ("x64", "arm64"):
                (root / package_name(system, arch)).write_bytes(arch.encode())
        SIGN["sign"](root, key, public, "3.0", prerelease=True)
        verify = SIGN["verify_published"]

        def copy(release, asset, target, source, *args, **kwargs):
            target.write_bytes((root / asset.name).read_bytes())

        def metadata(source, tag, name, cancel):
            return (root / name).read_bytes()

        with patch.dict(verify.__globals__, APP_VERSION="3.0", UPDATE_PUBLIC_KEY=public), patch(
                "stockwidget.data.update_download._metadata", side_effect=metadata) as get, patch(
                "stockwidget.data.update_download._transfer", side_effect=copy) as transfer, patch("builtins.print"):
            verify(True)
            self.assertEqual([c.args[3] for c in transfer.call_args_list], ["GitHub"] * 4 + ["Gitee"] * 4)
            get.side_effect = lambda source, *args: metadata(source, *args) + (b" " if source == "Gitee" else b"")
            with self.assertRaisesRegex(SystemExit, "清单不一致"):
                verify(True)
