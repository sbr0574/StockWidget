from hashlib import sha256
from pathlib import Path
import tempfile
import threading
import unittest
from unittest.mock import patch

import requests

from stockwidget.core.updates import Package, Release, UpdateError
from stockwidget.data import update_download as client


class Response:
    def __init__(self, *chunks, code=200, **headers):
        self.status_code = code
        self.headers = headers
        self.chunks = chunks
        self.is_redirect = code == 302

    def __enter__(self):
        return self

    def __exit__(self, *_):
        pass

    def iter_content(self, *_):
        for chunk in self.chunks:
            if isinstance(chunk, Exception):
                raise chunk
            yield chunk


class DownloadTests(unittest.TestCase):
    def setUp(self):
        self.temp = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.release = Release("v3.0", "GitHub")
        self.asset = Package("StockWidget-Windows-x64.zip", 6, sha256(b"abcdef").hexdigest())
        self.verify = self.enterContext(patch.object(client, "verify_manifest", return_value=self.asset))
        self.get = self.enterContext(patch.object(client.requests, "get"))
        self.cancel = threading.Event()
        self.progress = []

    def download(self, *responses, metadata=True):
        self.get.side_effect = ([Response(b"body"), Response(b"sig")] if metadata else []) + list(responses)
        return client.download(self.release, self.asset.name, self.temp, self.cancel, self.progress.append)[0]

    def test_redirect_and_connection_failure_fall_back_to_exact_same_tag(self):
        path = self.download(Response(code=302, Location="https://release-assets.githubusercontent.com/file"),
                             requests.ConnectTimeout(), Response(b"abcdef"))
        self.assertEqual(path.read_bytes(), b"abcdef")
        self.assertEqual(self.progress[-1].source, "Gitee")
        self.assertIn("gitee.com/sbr0574/StockWidget/releases/download/v3.0/", self.get.call_args.args[0])

    def test_disconnected_github_uses_gitee_for_metadata_and_package(self):
        self.release = Release("v3.0", "Gitee")
        path = self.download(Response(b"abcdef"))
        self.assertEqual(path.read_bytes(), b"abcdef")
        self.assertTrue(all("gitee.com" in call.args[0] for call in self.get.call_args_list))

    def test_slow_primary_then_mirror_failure_resumes_original_stream(self):
        with patch.object(client._Speed, "measure", return_value=(1, True)):
            path = self.download(Response(b"abc", b"ignored"), Response(code=404),
                                 Response(b"def", code=206, **{"Content-Range": "bytes 3-5/6"}))
        self.assertEqual(path.read_bytes(), b"abcdef")
        self.assertEqual(self.get.call_args.kwargs["headers"]["Range"], "bytes=3-")
        self.assertEqual([p.source for p in self.progress if p.speed == 0], ["GitHub", "Gitee", "GitHub"])

    def test_speed_window_ignores_short_dips_and_exact_threshold(self):
        for speed, switch in ((51199, True), (51200, False), (51201, False)):
            with patch.object(client.time, "monotonic", side_effect=[0, 9, 10]):
                meter = client._Speed(1000)
                self.assertFalse(meter.measure(2000)[1])
                self.assertEqual(meter.measure(1000 + speed * 10), (speed, switch))

    def test_no_append_when_server_ignores_range(self):
        (self.temp / f"Gitee-{self.asset.sha256}.part").write_bytes(b"abc")
        path = self.download(requests.ReadTimeout(), Response(b"abcdef"))
        self.assertEqual(path.read_bytes(), b"abcdef")
        self.assertIn("Range", self.get.call_args.kwargs["headers"])

    def test_wrong_offset_is_rejected(self):
        with self.assertRaisesRegex(UpdateError, "范围"):
            self.download(Response(b"abc", requests.ConnectionError()), Response(code=404),
                          Response(b"def", code=206, **{"Content-Range": "bytes 0-2/6"}))
        self.assertFalse((self.temp / self.asset.name).exists())

    def test_integrity_failure_and_cancel_do_not_publish_file(self):
        with self.assertRaisesRegex(UpdateError, "校验"):
            self.download(Response(b"abcdef"[::-1]))
        self.cancel.set()
        with self.assertRaises(client.Cancelled):
            self.download()
        self.assertEqual(list(self.temp.iterdir()), [])

    def test_signature_failure_does_not_switch_to_unsigned_packages(self):
        self.verify.side_effect = UpdateError("签名无效")
        with self.assertRaisesRegex(UpdateError, "签名"):
            self.download()
        self.assertEqual(self.get.call_count, 2)

    def test_untrusted_redirect_and_proxy_error_do_not_leak_credentials(self):
        with self.assertRaises(UpdateError) as raised:
            self.download(Response(code=302, Location="http://other.test/path"),
                          requests.exceptions.ProxyError("user:password@proxy"), metadata=False)
        self.assertNotIn("password", str(raised.exception))
        self.assertIn("跳转", str(raised.exception))
        self.assertEqual(self.get.call_count, 2)
