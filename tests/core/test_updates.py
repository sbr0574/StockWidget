import base64
import io
import json
import os
from pathlib import Path
import runpy
import shutil
import subprocess
import tempfile
import textwrap
import unittest
from unittest.mock import Mock, patch

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

import package
from stockwidget.constants import APP_PRERELEASE, APP_VERSION
from stockwidget.core.updates import (
    DEVELOPMENT, REPOSITORY, STABLE, Release, UpdateError, package_name,
    platform_arch_label, select_release, verify_manifest, version_key,
)
from stockwidget.data.update_check import find_release

SIGN = runpy.run_path(str(Path(__file__).resolve().parents[2] / ".github/scripts/sign-updates.py"))


class ReleaseTests(unittest.TestCase):
    def test_version_order_and_rejection(self):
        self.assertEqual(version_key("v2.2"), version_key("2.2.0.0"))
        versions = ["2.2", "2.2.0.1", "2.3", "2.3.1", "2.4", "10.0"]
        self.assertEqual(sorted(reversed(versions), key=version_key), versions)
        for invalid in (
            "", None, "latest", "v2.2/other", "v1.x", "1.2.3.4.5", "65536", "v2.2\n",
            "2.3-dev.1", "2.3-alpha", "2.3-beta.2", "2.3-rc1",
        ):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                version_key(invalid)

    def test_channel_filters_drafts_and_previews(self):
        entries = [
            {"tag_name": "v2.3.1", "prerelease": True},
            {"tag_name": "v2.3"},
            {"tag_name": "v2.4", "prerelease": True},
            {"tag_name": "v2.4-beta.1", "prerelease": True},
            {"tag_name": "v3", "draft": True},
            {"tag_name": "../../v5"},
        ]
        self.assertEqual(select_release(entries, STABLE, "GitHub").version, "2.3")
        newer = select_release(entries, DEVELOPMENT, "GitHub")
        self.assertTrue(newer.preview)
        self.assertEqual(newer.version, "2.4")
        self.assertFalse(newer.newer_than("2.4"))
        self.assertTrue(newer.newer_than("2.3.9"))
        self.assertTrue(Release("v2.4.1", "GitHub").newer_than("2.4"))

    def test_platform_arch_label(self):
        self.assertEqual(platform_arch_label("darwin", "arm64"), "macOS arm64")
        self.assertEqual(platform_arch_label("darwin", "x86_64"), "macOS x64")
        self.assertEqual(platform_arch_label("win32", "AMD64"), "Windows x64")
        self.assertEqual(platform_arch_label("win32", "ARM64"), "Windows arm64")
        self.assertEqual(platform_arch_label("linux", "x86_64"), "Linux x64")
        self.assertEqual(platform_arch_label("linux", "aarch64"), "Linux arm64")

    def test_dev_query_keeps_channel_on_fallback(self):
        response = Mock(status_code=200)
        response.json.return_value = [{"tag_name": "v2.3.1", "prerelease": True}]
        with patch("stockwidget.data.update_check.requests.get",
                   side_effect=[Mock(status_code=503), response]) as get:
            release = find_release(DEVELOPMENT)
        self.assertEqual(release.source, "Gitee")
        self.assertTrue(release.preview)
        for call in get.call_args_list:
            self.assertIn("/releases?", call.args[0])

    def test_native_versions_use_digits(self):
        command = package.build_nuitka_command(system="win32", app_name="StockWidget", app_version="2.3.1")
        self.assertIn("--file-version=2.3.1", command)
        with self.assertRaises(ValueError):
            package.build_nuitka_command(system="win32", app_name="StockWidget", app_version="2.3-beta.1")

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
        SIGN["sign"](root, key, public, "2.3.1", prerelease=True)
        body = (root / "update.json").read_bytes()
        sig = (root / "update.json.sig").read_bytes()
        name = package_name("darwin", "arm64")
        good = Release("v2.3.1", "Gitee", True)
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

        with patch.dict(verify.__globals__, APP_VERSION="3.0", APP_PRERELEASE=True, UPDATE_PUBLIC_KEY=public), patch(
                "stockwidget.data.update_download._metadata", side_effect=metadata) as get, patch(
                "stockwidget.data.update_download._transfer", side_effect=copy) as transfer, patch("builtins.print"):
            verify()
            self.assertEqual([c.args[3] for c in transfer.call_args_list], ["GitHub"] * 4 + ["Gitee"] * 4)
            with patch.dict(verify.__globals__, APP_PRERELEASE=False), self.assertRaisesRegex(SystemExit, "所选版本不符"):
                verify()
            get.side_effect = lambda source, *args: metadata(source, *args) + (b" " if source == "Gitee" else b"")
            with self.assertRaisesRegex(SystemExit, "清单不一致"):
                verify()


class ActionsSigningTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.files = [package_name(system, arch) for system in ("darwin", "win32") for arch in ("x64", "arm64")]
        for name in self.files:
            (self.root / name).write_bytes(name.encode())
        self.key = Ed25519PrivateKey.generate()
        self.public = self.key.public_key().public_bytes_raw().hex()
        self.env = {
            "GITHUB_REPOSITORY": REPOSITORY,
            "GITHUB_REF": "refs/tags/v2.3",
            "STOCKWIDGET_UPDATE_PRIVATE_KEY": base64.b64encode(self.key.private_bytes_raw()).decode(),
        }

    def run_signer(self, version="2.3", *, preview=True):
        main = SIGN["main"]
        argv = ["sign-updates.py", "--github-actions", "--directory", str(self.root)]
        output = io.StringIO()
        with (
            patch.dict(main.__globals__, APP_VERSION=version, APP_PRERELEASE=preview, UPDATE_PUBLIC_KEY=self.public,
                       KEY_PATH=self.root / "local.key"),
            patch.dict(os.environ, self.env),
            patch("sys.argv", argv),
            patch("sys.stdout", output),
            patch("sys.stderr", output),
        ):
            try:
                main()
            finally:
                self.assertNotIn("STOCKWIDGET_UPDATE_PRIVATE_KEY", os.environ)
                if secret := self.env["STOCKWIDGET_UPDATE_PRIVATE_KEY"]:
                    self.assertNotIn(secret, output.getvalue())

    def test_release_artifacts_verify_with_the_client(self):
        for version, ref, preview in (
            ("2.3", "refs/tags/v2.3", True),
            ("2.3.1", "refs/tags/v2.3.1", True),
            ("2.3.2", "refs/tags/v2.3.2", False),
            ("2.4", "refs/heads/dev", False),
            ("2.4", "refs/heads/main", True),
        ):
            with self.subTest(ref=ref):
                self.env["GITHUB_REF"] = ref
                self.run_signer(version, preview=preview)
                self.assertCountEqual([p.name for p in self.root.iterdir()],
                                      self.files + ["update.json", "update.json.sig"])
                body = (self.root / "update.json").read_bytes()
                signature = (self.root / "update.json.sig").read_bytes()
                release = Release(f"v{version}", "Gitee", preview)
                for name in self.files:
                    verify_manifest(body, signature, self.public, release, name).check_file(self.root / name)

    def test_invalid_secret_never_uses_local_key_or_exposes_value(self):
        (self.root / "local.key").write_bytes(self.key.private_bytes_raw())
        wrong = Ed25519PrivateKey.generate().private_bytes_raw()
        for value, message in (("", "缺少"), ("invalid!", "格式错误"), ("AA==", "格式错误"),
                               (base64.b64encode(wrong).decode(), "不匹配")):
            with self.subTest(message=message):
                self.env["STOCKWIDGET_UPDATE_PRIVATE_KEY"] = value
                with self.assertRaisesRegex(SystemExit, message) as failure:
                    self.run_signer()
                if value:
                    self.assertNotIn(value, str(failure.exception))
                self.assertFalse(list(self.root.glob("update.json*")))

    def test_wrong_repository_ref_or_incomplete_packages_fail_before_writing(self):
        for field, value in (("GITHUB_REPOSITORY", "fork/StockWidget"), ("GITHUB_REF", "refs/tags/v2.4"),
                             ("GITHUB_REF", "refs/heads/feature")):
            with self.subTest(value=value), patch.dict(self.env, {field: value}), self.assertRaises(SystemExit):
                self.run_signer()
        (self.root / self.files[0]).unlink()
        with self.assertRaisesRegex(SystemExit, self.files[0]):
            self.run_signer()
        self.assertFalse(list(self.root.glob("update.json*")))


class ChangelogAndReleaseWorkflowTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(__file__).resolve().parents[2]
        self.extractor = runpy.run_path(str(self.root / ".github/scripts/extract-changelog.py"))

    def test_extracts_current_app_version_from_repo_changelog(self):
        changelog = (self.root / "CHANGELOG.md").read_text(encoding="utf-8")
        notes = self.extractor["extract_version_notes"](changelog, APP_VERSION)
        self.assertIn("### 新增", notes)
        self.assertIn("### 优化", notes)
        self.assertIn("### 修复", notes)
        self.assertNotIn("<details", notes)
        self.assertNotIn("开发验证", notes)

    def test_extract_version_notes_stops_at_next_section_and_rejects_invalid(self):
        extract = self.extractor["extract_version_notes"]
        sample = "# 更新日志\n\n## 2.3\n\n### 新增\n- 功能 A\n\n## 2.2\n\n### 修复\n- 旧修复\n"
        notes = extract(sample, "2.3")
        self.assertEqual(notes, "### 新增\n- 功能 A\n")
        self.assertNotIn("旧修复", notes)
        with self.assertRaisesRegex(ValueError, "未找到"):
            extract(sample, "9.9")
        with self.assertRaisesRegex(ValueError, "为空"):
            extract("## 2.3\n\n## 2.2\n- x\n", "2.3")
        with self.assertRaisesRegex(ValueError, "details"):
            extract("## 2.3\n- x\n<details><summary>开发验证</summary></details>\n", "2.3")

    def test_cli_validates_tag_and_writes_github_output(self):
        tmp = Path(self.enterContext(tempfile.TemporaryDirectory()))
        out_md = tmp / "notes.md"
        gh_out = tmp / "github_output.txt"
        main = self.extractor["main"]
        with patch("sys.argv", [
            "extract-changelog.py", "--tag", "v0.0.1", "--output", str(out_md),
        ]):
            with self.assertRaisesRegex(SystemExit, "不一致"):
                main()
        with patch("sys.argv", [
            "extract-changelog.py", "--tag", f"v{APP_VERSION}",
            "--output", str(out_md), "--github-output", str(gh_out),
        ]), patch("builtins.print"):
            main()
        self.assertTrue(out_md.is_file())
        self.assertIn("### 新增", out_md.read_text(encoding="utf-8"))
        output_text = gh_out.read_text(encoding="utf-8")
        self.assertIn(f"version={APP_VERSION}\n", output_text)
        self.assertIn(f"tag=v{APP_VERSION}\n", output_text)
        self.assertIn(f"prerelease={str(APP_PRERELEASE).lower()}\n", output_text)

    def test_invalid_release_type_cannot_sign_or_produce_release_metadata(self):
        tmp = Path(self.enterContext(tempfile.TemporaryDirectory()))
        for script, args in (
            (SIGN, ["--directory", str(tmp)]),
            (self.extractor, ["--tag", f"v{APP_VERSION}", "--output", str(tmp / "notes.md")]),
        ):
            main = script["main"]
            with (
                patch.dict(main.__globals__, APP_PRERELEASE="False", KEY_PATH=tmp / "no-key"),
                patch("sys.argv", ["script", *args]),
                patch("sys.stderr", new_callable=io.StringIO) as error,
                self.assertRaises(SystemExit),
            ):
                main()
            self.assertIn("APP_PRERELEASE", error.getvalue())
        self.assertFalse(list(tmp.iterdir()))

    @unittest.skipUnless(os.name == "posix" and shutil.which("bash") and shutil.which("jq"), "需要 bash 与 jq")
    def test_publish_step_checks_signed_metadata_before_creating_or_editing_release(self):
        workflow = (self.root / ".github/workflows/build-release.yml").read_text(encoding="utf-8")
        step = workflow.split("- name: Publish GitHub Release", 1)[1].split("run: |\n", 1)[1]
        # 仅提供 jq 和记录命令的 gh 函数，避免访问真实仓库或继承令牌。
        script = """
            gh() {
                echo "$@" >> commands
                if [[ "$2" == "view" ]]; then [[ "$EXISTS" == "yes" ]]; fi
            }
        """ + textwrap.dedent(step)
        tmp = Path(self.enterContext(tempfile.TemporaryDirectory()))
        (tmp / "jq").symlink_to(shutil.which("jq"))
        for platform, formats in (("Windows", ["zip"]), ("macOS", ["dmg"]), ("Linux", ["zip", "deb", "rpm"])):
            for arch in ("x64", "arm64"):
                for extension in formats:
                    (tmp / f"StockWidget-{platform}-{arch}.{extension}").write_bytes(b"package")
        (tmp / "update.json.sig").write_bytes(b"signature")
        commands = tmp / "commands"

        def publish(tag, preview, flag, exists="no"):
            commands.write_text("")
            (tmp / "update.json").write_text(json.dumps({"tag": tag, "preview": preview}))
            env = dict(PATH=str(tmp), TAG="v2.3", PRERELEASE=flag, EXISTS=exists, NOTES_FILE="notes.md",
                       ASSETS_DIR=str(tmp))
            return subprocess.run([shutil.which("bash"), "-c", script], cwd=tmp, env=env, capture_output=True, text=True)

        for preview in (True, False):
            flag = str(preview).lower()
            for exists, verb in (("no", "create"), ("yes", "edit")):
                with self.subTest(preview=preview, verb=verb):
                    result = publish("v2.3", preview, flag, exists)
                    self.assertEqual(result.returncode, 0, result.stderr)
                    call = commands.read_text().splitlines()[1]
                    self.assertTrue(call.startswith(f"release {verb} v2.3 "))
                    self.assertIn(f"--prerelease={flag}", call.split())
                    self.assertNotIn("-Setup.exe", commands.read_text())
                    for arch in ("x64", "arm64"):
                        self.assertIn(f"StockWidget-Windows-{arch}.zip", commands.read_text())
        for tag, preview, flag in (("v2.4", True, "true"), ("v2.3", True, "false"),
                                   ("v2.3", "false", "false"), ("v2.3", False, "")):
            self.assertNotEqual(publish(tag, preview, flag).returncode, 0)
            self.assertEqual(commands.read_text(), "")
        (tmp / "StockWidget-Windows-arm64.zip").unlink()
        self.assertNotEqual(publish("v2.3", False, "false").returncode, 0)
        self.assertEqual(commands.read_text(), "")

    def test_windows_workflow_only_builds_portable_packages(self):
        workflow = (self.root / ".github/workflows/build-windows.yml").read_text(encoding="utf-8")
        self.assertIn("StockWidget-Windows-${{ matrix.arch }}.zip", workflow)
        self.assertIn("StockWidget.files.json", workflow)
        self.assertIn("verify-build.py", workflow)
        for installer in ("-Setup.exe", "nsis", "package-windows.py", "verify-windows-installer.py"):
            self.assertNotIn(installer, workflow)

    def test_release_workflow_wires_all_platforms_and_auto_release(self):
        linux_wf = (self.root / ".github/workflows/build-linux.yml").read_text(encoding="utf-8")
        release_wf = (self.root / ".github/workflows/build-release.yml").read_text(encoding="utf-8")
        self.assertIn("workflow_call:", linux_wf)
        self.assertNotIn("tags:", linux_wf)
        self.assertIn("uses: ./.github/workflows/build-linux.yml", release_wf)
        self.assertIn("needs: [windows, macos, linux, sign]", release_wf)
        self.assertIn("github.event_name == 'push'", release_wf)
        self.assertIn("PRERELEASE: ${{ steps.notes.outputs.prerelease }}", release_wf)
        self.assertNotIn("inputs.prerelease", release_wf)
        self.assertNotIn("isPrerelease", release_wf)
        self.assertNotIn("needs.sign.outputs.prerelease", release_wf)
        self.assertIn("pattern: StockWidget-Windows-*.zip", release_wf)
        self.assertNotIn("-Setup.exe", release_wf)
        self.assertIn("pattern: StockWidget-macOS-*", release_wf)
        self.assertIn("extract-changelog.py", release_wf)
        self.assertIn("contents: write", release_wf)
        for asset in (
            "StockWidget-Windows-x64.zip",
            "StockWidget-Windows-arm64.zip",
            "StockWidget-macOS-x64.dmg",
            "StockWidget-macOS-arm64.dmg",
            "StockWidget-Linux-x64.zip",
            "StockWidget-Linux-arm64.zip",
            "StockWidget-Linux-x64.deb",
            "StockWidget-Linux-arm64.deb",
            "StockWidget-Linux-x64.rpm",
            "StockWidget-Linux-arm64.rpm",
            "update.json",
            "update.json.sig",
        ):
            self.assertIn(asset, release_wf)
        self.assertIn("gh release create", release_wf)
        self.assertIn("gh release upload", release_wf)
