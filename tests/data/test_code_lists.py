"""客户端代码列表加载、缓存和远端同步。"""

from datetime import datetime, timedelta, timezone
from pathlib import Path
from unittest.mock import MagicMock, Mock, call, patch
from urllib.parse import urlsplit
import base64
import json
import tempfile
import unittest

import requests

from stockwidget.constants import CODES_SOURCE_URLS, CODES_STATUS_FILE, CODE_LIST_FILES
from stockwidget.core.config_store import data_cache_dir, load_file, save_file
from stockwidget.data.code_lists import (
    CODES_HTTP_TIMEOUT,
    CodeDownloadError,
    CODES_RETRY_SECONDS,
    CodeListManager,
    fetch_json_from_url,
    next_code_check_delay,
)


UTC8 = timezone(timedelta(hours=8))


def _payload(filename: str, update_date: str) -> dict:
    code = filename.removesuffix(".json")
    return {
        "last_update": update_date,
        "codes": {
            code: {
                "code": code,
                "market": "",
                "type": "",
                "name": filename,
                "name_en": "",
                "py": "",
                "abbr": "",
            }
        },
    }


def _status(run_date: str, started_at: str) -> dict:
    return {
        "run_date": run_date,
        "started_at": started_at,
        "completed_at": started_at,
        "files": {},
    }


def _load_manager(resources: dict, local_status: dict, fetcher) -> CodeListManager:
    def load_local_file(filename, *, directory=None):
        return local_status if filename == CODES_STATUS_FILE else {}

    with (
        patch(
            "stockwidget.data.code_lists.load_json_from_resource",
            side_effect=lambda path: resources.get(path[2:], {}),
        ),
        patch(
            "stockwidget.data.code_lists.load_file",
            side_effect=load_local_file,
        ),
    ):
        manager = CodeListManager(fetcher=fetcher)
        manager.load_local()
    return manager


class NextCodeCheckDelayTests(unittest.TestCase):
    def test_checks_at_nine_and_skips_weekends(self):
        cases = (
            (datetime(2026, 8, 31, 8, 59, tzinfo=UTC8), 60),
            (datetime(2026, 8, 31, 9, 0, tzinfo=UTC8), 24 * 60 * 60),
            (datetime(2026, 8, 28, 9, 0, tzinfo=UTC8), 3 * 24 * 60 * 60),
        )
        for now, delay in cases:
            with self.subTest(now=now):
                self.assertEqual(next_code_check_delay(now), delay)


class CodeListManagerTests(unittest.TestCase):
    def setUp(self):
        self.local_date = "2026-08-28"
        self.local_status = _status(
            self.local_date, "2026-08-28T09:01:00+08:00"
        )
        self.resources = {
            name: _payload(name, self.local_date) for name in CODE_LIST_FILES
        }

    def test_startup_is_cached_and_date_comes_from_local_status(self):
        manager = _load_manager(self.resources, self.local_status, Mock())

        self.assertEqual(manager.state(), ("cached", self.local_date))
        from stockwidget.core.exchange_rates import FX_CODES
        self.assertEqual(len(manager.codes()), len(CODE_LIST_FILES) + len(FX_CODES))
        self.assertEqual(manager.codes()["fxusdcny"]["market"], "fx")

    def test_category_stats_returns_ordered_labels_counts_and_dates(self):
        from stockwidget.constants import CODE_LIST_LABELS

        resources = {
            name: _payload(name, "2026-10-27" if "index" in name else self.local_date)
            for name in CODE_LIST_FILES
        }
        resources["stock_sh.json"]["codes"]["sh600001"] = {
            "code": "600001", "market": "sh", "type": "沪", "name": "邯郸钢铁",
            "name_en": "", "py": "", "abbr": "",
        }
        resources.pop("futures_sh.json")
        manager = _load_manager(resources, self.local_status, Mock())

        stats = manager.category_stats()
        self.assertEqual([item["filename"] for item in stats], list(CODE_LIST_FILES))
        self.assertEqual([item["label"] for item in stats], [CODE_LIST_LABELS[name] for name in CODE_LIST_FILES])
        by_name = {item["filename"]: item for item in stats}
        self.assertEqual(by_name["stock_sh.json"]["count"], 2)
        self.assertEqual(by_name["stock_sh.json"]["last_update"], self.local_date)
        self.assertEqual(by_name["index_cn.json"]["last_update"], "2026-10-27")
        self.assertEqual(by_name["futures_sh.json"]["count"], 0)
        self.assertEqual(by_name["futures_sh.json"]["last_update"], "")

    def test_same_remote_run_time_marks_current_without_downloading_lists(self):
        fetched = []

        def fetcher(url):
            fetched.append(url)
            return self.local_status

        manager = _load_manager(self.resources, self.local_status, fetcher)
        with patch("stockwidget.data.code_lists.save_file") as save:
            result = manager.sync_remote(
                now=datetime(2026, 8, 31, 10, 0, tzinfo=UTC8)
            )

        self.assertEqual(result["state"], "current")
        self.assertEqual(result["date"], self.local_date)
        self.assertEqual(result["updated"], ())
        self.assertEqual(len(fetched), 1)
        save.assert_not_called()

    def manifest(self, *changed):
        status = _status("2026-09-01", "2026-09-01T09:01:00+08:00")
        status["files"] = {name: {"last_update": "2026-09-01" if name in changed else self.local_date,
                                  "updated": name in changed, "error": False} for name in CODE_LIST_FILES}
        return status

    def test_same_manifest_repairs_only_file_reverted_to_old_resource(self):
        name = "stock_sh.json"
        status = self.manifest(name)
        fetch = Mock(side_effect=[status, _payload(name, "2026-09-01"), status])
        manager = _load_manager(self.resources, status, fetch)
        with patch("stockwidget.data.code_lists.save_file") as save:
            self.assertEqual(manager.sync_remote()["updated"], (name,))
            self.assertEqual([item.args[1] for item in save.call_args_list], [name, CODES_STATUS_FILE])
            self.assertEqual(manager.sync_remote()["updated"], ())
        self.assertEqual(fetch.call_count, 3)
        self.assertEqual(manager.category_stats()[0]["last_update"], "2026-09-01")

    def test_new_run_with_unchanged_contents_only_updates_manifest(self):
        status = self.manifest()
        fetch = Mock(return_value=status)
        manager = _load_manager(self.resources, self.local_status, fetch)
        before = manager.codes()
        with patch("stockwidget.data.code_lists.save_file") as save:
            result = manager.sync_remote()
            save.assert_called_once_with(status, CODES_STATUS_FILE, directory=data_cache_dir())
        self.assertEqual(result["updated"], ())
        self.assertIs(manager.codes(), before)
        self.assertEqual(fetch.call_count, 1)

    def test_rejects_lagging_mirror_and_incomplete_status_without_overwriting_cache(self):
        name = "stock_hk.json"
        status = self.manifest(name)
        for problem in ("older", "missing", "lagging"):
            def fetch(url):
                if name in url:
                    return self.resources[name]
                if problem == "older":
                    return _status("2026-07-01", "2026-07-01")
                if problem == "missing":
                    return {**status, "files": {name: status["files"][name]}}
                return status

            manager = _load_manager(self.resources, self.local_status, fetch)
            with self.subTest(problem=problem), patch("stockwidget.data.code_lists.save_file") as save:
                self.assertEqual(manager.sync_remote()["state"], "cached")
                self.assertTrue(manager.last_error())
                save.assert_not_called()

    def test_server_failure_keeps_old_category_and_publishes_good_changes_once(self):
        name = "stock_hk.json"
        status = self.manifest(name)
        status["files"]["stock_sh.json"].update(error=True, error_message="private URL")
        fetch = Mock(side_effect=[status, _payload(name, "2026-09-01"), status])
        manager = _load_manager(self.resources, self.local_status, fetch)
        with patch("stockwidget.data.code_lists.save_file") as save:
            first = manager.sync_remote()
            self.assertEqual((first["state"], first["updated"]), ("partial", (name,)))
            self.assertEqual(manager.state(), ("partial", status["run_date"]))
            self.assertEqual(first["retry_seconds"], CODES_RETRY_SECONDS)
            self.assertIn("沪市股票", manager.last_error())
            self.assertNotIn("private", manager.last_error())
            self.assertTrue(manager.category_stats()[0]["error"])
            self.assertEqual(manager.category_stats()[0]["last_update"], self.local_date)
            self.assertEqual(manager.sync_remote()["updated"], ())
            self.assertEqual([args.args[1] for args in save.call_args_list], [name, CODES_STATUS_FILE])

    def test_partial_manifest_survives_restart_and_recovery_only_downloads_the_repaired_category(self):
        good, failed = "stock_hk.json", "futures_sh.json"
        partial = self.manifest(good)
        partial["files"][failed].update(error=True, error_message="响应不是有效 JSON")
        partial["has_errors"] = True
        recovered = self.manifest(failed)
        recovered["files"][good].update(last_update=partial["run_date"])
        recovered["started_at"] = "2026-09-01T10:00:00+08:00"
        fetch = Mock(side_effect=[partial, _payload(good, partial["run_date"]), partial,
                                  recovered, _payload(failed, recovered["run_date"])])
        with (tempfile.TemporaryDirectory() as root,
              patch("stockwidget.data.code_lists.data_cache_dir", return_value=root),
              patch("stockwidget.data.code_lists.load_json_from_resource", side_effect=lambda p: self.resources[p[2:]])):
            manager = CodeListManager(fetch)
            manager.load_local()
            self.assertEqual(manager.sync_remote()["updated"], (good,))
            self.assertIn("上期所期货", manager.last_error())
            self.assertIn("JSON", manager.last_error())
            self.assertEqual(load_file(CODES_STATUS_FILE, directory=root), partial)
            restarted = CodeListManager(fetch)
            restarted.load_local()
            self.assertTrue(restarted.category_stats()[-1]["error"])
            self.assertEqual(restarted.sync_remote()["updated"], ())
            self.assertEqual(restarted.state(), ("partial", partial["run_date"]))
            self.assertEqual(fetch.call_count, 3)
            self.assertEqual(restarted.sync_remote()["updated"], (failed,))
            self.assertEqual(restarted.state(), ("current", recovered["run_date"]))
            self.assertFalse(restarted.category_stats()[-1]["error"])
            self.assertEqual(restarted.last_error(), "")
            self.assertEqual(load_file(CODES_STATUS_FILE, directory=root), recovered)

    def test_server_total_failure_cannot_certify_a_new_check_date(self):
        status = self.manifest()
        for entry in status["files"].values():
            entry["error"] = True
        manager = _load_manager(self.resources, self.local_status, Mock(return_value=status))
        with patch("stockwidget.data.code_lists.save_file") as save:
            self.assertEqual(manager.sync_remote()["state"], "cached")
            self.assertTrue(manager.last_error())
            self.assertEqual(manager.state(), ("cached", self.local_date))
            save.assert_not_called()

    def test_partial_manifest_must_not_be_written_after_a_local_save_failure(self):
        name = "stock_hk.json"
        status = self.manifest(name)
        status["files"]["futures_sh.json"]["error"] = True
        fetch = Mock(side_effect=[status, _payload(name, status["run_date"]), status])
        manager = _load_manager(self.resources, self.local_status, fetch)
        with patch("stockwidget.data.code_lists.save_file", side_effect=PermissionError) as save:
            self.assertEqual(manager.sync_remote()["state"], "cached")
            self.assertIn("保存失败", manager.last_error())
            self.assertEqual(manager.state()[1], self.local_date)
            save.assert_called_once()
        with patch("stockwidget.data.code_lists.save_file") as save:
            self.assertEqual(manager.sync_remote()["state"], "partial")
            self.assertEqual([args.args[1] for args in save.call_args_list], [name, CODES_STATUS_FILE])

    def test_same_day_revision_and_older_download_retry_another_mirror(self):
        name = "stock_sh.json"
        status = self.manifest(name)
        local = {**status, "started_at": "2026-09-01T08:01:00+08:00"}
        data = _payload(name, "2026-09-01")
        data["codes"]["stock_sh"]["name"] = "更新后的名称"
        fetch = Mock(side_effect=[status, self.resources[name], data])
        manager = _load_manager({**self.resources, name: _payload(name, "2026-09-01")}, local, fetch)
        with patch("stockwidget.data.code_lists.save_file"):
            self.assertEqual(manager.sync_remote()["updated"], (name,))
        self.assertEqual(manager.codes()["stock_sh"]["name"], "更新后的名称")
        self.assertEqual(fetch.call_count, 3)
        self.assertIn("gitee", fetch.call_args.args[0])

    def test_does_not_downgrade_to_legacy_manifest_or_older_file(self):
        for local, status in ((self.manifest(), _status("2026-09-02", "2026-09-02")),
                              (self.local_status, _status("2026-09-02", "2026-09-02"))):
            def fetch(url):
                return status if CODES_STATUS_FILE in url else _payload(CODE_LIST_FILES[0], "2026-08-01")
            manager = _load_manager(self.resources, local, fetch)
            with self.subTest(modern=bool(local["files"])), patch("stockwidget.data.code_lists.save_file") as save:
                self.assertEqual(manager.sync_remote()["state"], "cached")
                save.assert_not_called()

    def test_newer_remote_run_downloads_all_nine_and_saves_status_last(self):
        remote_date = "2026-08-31"
        remote_status = _status(
            remote_date, "2026-08-31T09:01:00+08:00"
        )
        payloads = {
            name: _payload(name, remote_date) for name in CODE_LIST_FILES
        }

        def fetcher(url):
            filename = urlsplit(url).path.rsplit("/", 1)[-1]
            return remote_status if filename == CODES_STATUS_FILE else payloads[filename]

        manager = _load_manager(self.resources, self.local_status, fetcher)
        with patch("stockwidget.data.code_lists.save_file") as save:
            result = manager.sync_remote(
                now=datetime(2026, 8, 31, 10, 0, tzinfo=UTC8)
            )

        self.assertEqual(result["state"], "current")
        self.assertEqual(result["date"], remote_date)
        self.assertEqual(result["updated"], CODE_LIST_FILES)
        self.assertEqual(manager.state(), ("current", remote_date))
        self.assertEqual(save.call_count, len(CODE_LIST_FILES) + 1)
        self.assertEqual(save.call_args_list[-1], call(remote_status, CODES_STATUS_FILE, directory=data_cache_dir()))
        for filename in CODE_LIST_FILES:
            self.assertIn(call(payloads[filename], filename, directory=data_cache_dir()), save.call_args_list)

    def test_started_at_distinguishes_two_runs_on_same_date(self):
        remote_status = _status(
            self.local_date, "2026-08-28T10:01:00+08:00"
        )
        payloads = {
            name: _payload(name, self.local_date) for name in CODE_LIST_FILES
        }

        def fetcher(url):
            filename = urlsplit(url).path.rsplit("/", 1)[-1]
            return remote_status if filename == CODES_STATUS_FILE else payloads[filename]

        manager = _load_manager(self.resources, self.local_status, fetcher)
        with patch("stockwidget.data.code_lists.save_file") as save:
            result = manager.sync_remote(
                now=datetime(2026, 8, 28, 11, 0, tzinfo=UTC8)
            )

        self.assertEqual(result["updated"], CODE_LIST_FILES)
        self.assertEqual(save.call_count, len(CODE_LIST_FILES) + 1)

    def test_status_failure_checks_on_weekend_and_retries_in_half_hour(self):
        fetcher = Mock(return_value=None)
        manager = _load_manager(self.resources, self.local_status, fetcher)

        result = manager.sync_remote(
            now=datetime(2026, 8, 29, 12, 0, tzinfo=UTC8)
        )

        self.assertEqual(result["state"], "cached")
        self.assertEqual(result["date"], self.local_date)
        self.assertEqual(result["retry_seconds"], CODES_RETRY_SECONDS)
        self.assertEqual(fetcher.call_count, len(CODES_SOURCE_URLS))
        self.assertIn("raw.githubusercontent.com", fetcher.call_args_list[0].args[0])
        self.assertIn("gitee", fetcher.call_args_list[1].args[0])

    def test_one_list_failure_saves_nothing_and_keeps_cached(self):
        remote_status = _status(
            "2026-08-31", "2026-08-31T09:01:00+08:00"
        )

        def fetcher(url):
            filename = urlsplit(url).path.rsplit("/", 1)[-1]
            if filename == CODES_STATUS_FILE:
                return remote_status
            if filename == "stock_hk.json":
                return None
            return _payload(filename, "2026-08-31")

        manager = _load_manager(self.resources, self.local_status, fetcher)
        with patch("stockwidget.data.code_lists.save_file") as save:
            result = manager.sync_remote(
                now=datetime(2026, 8, 31, 10, 0, tzinfo=UTC8)
            )

        self.assertEqual(result["state"], "cached")
        self.assertEqual(result["date"], self.local_date)
        self.assertEqual(result["retry_seconds"], CODES_RETRY_SECONDS)
        save.assert_not_called()

    def test_incomplete_local_lists_force_full_download(self):
        resources = dict(self.resources)
        resources.pop(CODE_LIST_FILES[-1])
        payloads = {
            name: _payload(name, self.local_date) for name in CODE_LIST_FILES
        }

        def fetcher(url):
            filename = urlsplit(url).path.rsplit("/", 1)[-1]
            return self.local_status if filename == CODES_STATUS_FILE else payloads[filename]

        manager = _load_manager(resources, self.local_status, fetcher)
        with patch("stockwidget.data.code_lists.save_file") as save:
            result = manager.sync_remote(
                now=datetime(2026, 8, 31, 10, 0, tzinfo=UTC8)
            )

        self.assertEqual(result["updated"], CODE_LIST_FILES)
        self.assertEqual(save.call_count, len(CODE_LIST_FILES) + 1)

    def test_remote_file_falls_back_from_github_to_gitee(self):
        fetched = []

        def fetcher(url):
            fetched.append(url)
            return {"ok": True} if "gitee" in url else None

        manager = CodeListManager(fetcher=fetcher)
        self.assertEqual(manager._fetch_remote("test.json"), {"ok": True})
        self.assertIn("raw.githubusercontent.com", fetched[0])
        self.assertIn("gitee", fetched[1])

    def test_failed_github_is_not_retried_for_every_file(self):
        fetched = []
        remote_status = _status("2026-09-09", "2026-09-09T09:00:00+08:00")

        def fetcher(url):
            fetched.append(url)
            if "githubusercontent" in url:
                raise requests.ConnectTimeout("GitHub timeout")
            filename = urlsplit(url).path.rsplit("/", 1)[-1]
            return remote_status if filename == CODES_STATUS_FILE else _payload(filename, "2026-09-09")

        manager = _load_manager(self.resources, self.local_status, fetcher)
        with patch("stockwidget.data.code_lists.save_file"):
            result = manager.sync_remote()

        self.assertEqual(result["state"], "current")
        self.assertEqual(sum("githubusercontent" in url for url in fetched), 1)
        self.assertEqual(len(fetched), len(CODE_LIST_FILES) + 2)
        self.assertEqual(manager.last_error(), "")

    def test_retry_keeps_downloads_from_same_run(self):
        fetched = []
        failed = True
        remote_status = _status("2026-09-09", "2026-09-09T09:00:00+08:00")

        def fetcher(url):
            filename = urlsplit(url).path.rsplit("/", 1)[-1]
            fetched.append(filename)
            if filename == CODES_STATUS_FILE:
                return remote_status
            if filename == "stock_hk.json" and failed:
                return None
            return _payload(filename, "2026-09-09")

        manager = _load_manager(self.resources, self.local_status, fetcher)
        with patch("stockwidget.data.code_lists.save_file") as save:
            self.assertEqual(manager.sync_remote()["state"], "cached")
            self.assertIn("stock_hk.json", manager.last_error())
            save.assert_not_called()
            failed = False
            self.assertEqual(manager.sync_remote()["state"], "current")
        self.assertEqual(fetched.count("stock_sh.json"), 1)
        self.assertEqual(manager.last_error(), "")

    def test_new_remote_run_discards_partial_downloads(self):
        run_date = "2026-09-08"

        def fetcher(url):
            filename = urlsplit(url).path.rsplit("/", 1)[-1]
            if filename == CODES_STATUS_FILE:
                return _status(run_date, f"{run_date}T09:00:00+08:00")
            if filename == "stock_hk.json" and run_date == "2026-09-08":
                return None
            return _payload(filename, run_date)

        manager = _load_manager(self.resources, self.local_status, fetcher)
        with patch("stockwidget.data.code_lists.save_file") as save:
            manager.sync_remote()
            run_date = "2026-09-09"
            manager.sync_remote()
        self.assertEqual(save.call_args_list[0].args[0]["last_update"], "2026-09-09")

    def test_preferred_mirror_can_fall_back_when_it_fails(self):
        manager = CodeListManager(fetcher=Mock(side_effect=[None, {"ok": True}]))
        manager._fetch_remote("test.json")
        fetcher = Mock(side_effect=[None, None, {"ok": True}])
        manager._fetcher = fetcher
        self.assertEqual(manager._fetch_remote("other.json"), {"ok": True})
        self.assertIn("gitee", fetcher.call_args_list[0].args[0])
        self.assertIn("/api/v5/", fetcher.call_args_list[1].args[0])
        self.assertIn("githubusercontent", fetcher.call_args_list[2].args[0])


class FetchJsonTests(unittest.TestCase):
    @patch("stockwidget.data.code_lists.requests.get")
    def test_gitee_api_content_is_decoded(self, get):
        payload = _payload("stock_hk.json", "2026-09-09")
        encoded = base64.b64encode(json.dumps(payload).encode()).decode()
        response = Mock()
        response.iter_content.return_value = [json.dumps({"encoding": "base64", "content": encoded}).encode()]
        get.return_value = MagicMock()
        get.return_value.__enter__.return_value = response
        result = fetch_json_from_url(CODES_SOURCE_URLS[-1].format(name="stock_hk.json"))
        self.assertEqual(result, payload)

    @patch("stockwidget.data.code_lists.requests.get")
    def test_request_failures_preserve_specific_reasons(self, get):
        response = requests.Response()
        response.status_code = 429
        for error, expected in ((requests.ConnectTimeout(), "连接超时"),
                                (requests.ReadTimeout(), "读取超时"),
                                (requests.exceptions.ProxyError(), "代理请求失败"),
                                (requests.exceptions.SSLError(), "安全连接失败（SSL）"),
                                (requests.HTTPError(response=response), "HTTP 429：请求过于频繁"),
                                (requests.HTTPError(), "HTTP 请求失败")):
            with self.subTest(error=type(error).__name__):
                get.side_effect = error
                with self.assertRaises(CodeDownloadError) as caught:
                    fetch_json_from_url("https://example.com/test.json")
                self.assertEqual(str(caught.exception), expected)
                self.assertIs(caught.exception.__cause__, error)

    @patch("stockwidget.data.code_lists.requests.get")
    def test_html_response_is_rejected_and_connection_closed(self, get):
        response = Mock()
        response.iter_content.return_value = [b"<html>Access denied</html>"]
        get.return_value = MagicMock()
        get.return_value.__enter__.return_value = response
        with self.assertRaisesRegex(CodeDownloadError, "JSON"):
            fetch_json_from_url("https://example.com/test.json")
        get.return_value.__exit__.assert_called_once()

    @patch("stockwidget.data.code_lists.monotonic", side_effect=[0, 1, 61])
    @patch("stockwidget.data.code_lists.requests.get")
    def test_slow_continuous_download_is_stopped(self, get, clock):
        response = Mock()
        response.iter_content.return_value = [b'{"ok":', b'true}']
        get.return_value = MagicMock()
        get.return_value.__enter__.return_value = response
        with self.assertRaisesRegex(CodeDownloadError, "耗时过长"):
            fetch_json_from_url("https://example.com/test.json")
        get.return_value.__exit__.assert_called_once()

    @patch("stockwidget.data.code_lists.requests.get")
    def test_separate_connect_and_read_timeouts(self, get):
        response = Mock()
        response.iter_content.return_value = [b'{"ok": true}']
        get.return_value = MagicMock()
        get.return_value.__enter__.return_value = response

        result = fetch_json_from_url("https://example.com/test.json")

        self.assertEqual(result, {"ok": True})
        get.assert_called_once_with(
            "https://example.com/test.json",
            timeout=CODES_HTTP_TIMEOUT,
            stream=True,
            headers={"Cache-Control": "no-cache", "User-Agent": "StockWidget"},
        )


class CodeCacheTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.enterContext(patch.dict("os.environ", {"APPDATA": self.temp.name}))
        env = patch("stockwidget.core.config_store.os.path.expanduser", return_value=self.temp.name)
        env.start()
        self.addCleanup(env.stop)
        # 固定缓存路径测试不应受内置代码表更新影响。
        resources = patch(
            "stockwidget.data.code_lists.load_json_from_resource", return_value={}
        )
        resources.start()
        self.addCleanup(resources.stop)

    def test_fixed_data_cache_is_loaded_without_touching_configuration(self):
        payload = _payload("stock_sh.json", "2026-09-09")
        status = _status("2026-09-09", "2026-09-09T09:00:00+08:00")
        save_file(payload, "stock_sh.json", directory=data_cache_dir())
        save_file(status, CODES_STATUS_FILE, directory=data_cache_dir())
        save_file({"watchlist": {}}, "stock_widget_config.json")

        manager = CodeListManager()
        manager.load_local()

        self.assertEqual(load_file("stock_sh.json", directory=data_cache_dir()), payload)
        self.assertEqual(load_file(CODES_STATUS_FILE, directory=data_cache_dir()), status)
        self.assertIn("stock_sh", manager.codes())
        self.assertEqual(load_file("stock_widget_config.json"), {"watchlist": {}})
        self.assertEqual(manager.state(), ("cached", "2026-09-09"))

    def test_root_cache_is_ignored_and_retained_when_using_builtin_resources(self):
        root_payload = _payload("stock_sh.json", "2026-09-10")
        root_status = _status("2026-09-10", "2026-09-10T09:00:00+08:00")
        resource = _payload("stock_sh.json", "2026-09-09")
        save_file(root_payload, "stock_sh.json")
        save_file(root_status, CODES_STATUS_FILE)
        with patch("stockwidget.data.code_lists.load_json_from_resource", side_effect=lambda path:
                   resource if path == ":/stock_sh.json" else {}):
            manager = CodeListManager()
            manager.load_local()
        self.assertEqual(manager._payloads["stock_sh.json"], resource)
        self.assertEqual(manager.state(), ("cached", ""))
        self.assertEqual(load_file("stock_sh.json"), root_payload)
        self.assertEqual(load_file(CODES_STATUS_FILE), root_status)
        self.assertFalse(Path(data_cache_dir()).exists())

    def test_root_files_do_not_override_fixed_data_cache(self):
        root_payload = _payload("stock_sh.json", "2026-09-10")
        root_status = _status("2026-09-10", "2026-09-10T09:00:00+08:00")
        save_file(root_payload, "stock_sh.json")
        save_file(root_status, CODES_STATUS_FILE)
        payload = _payload("stock_sh.json", "2026-09-09")
        status = _status("2026-09-09", "2026-09-09T09:00:00+08:00")
        save_file(payload, "stock_sh.json", directory=data_cache_dir())
        save_file(status, CODES_STATUS_FILE, directory=data_cache_dir())
        manager = CodeListManager()
        manager.load_local()
        self.assertEqual(manager._payloads["stock_sh.json"], payload)
        self.assertEqual(manager.state(), ("cached", "2026-09-09"))
        self.assertEqual(load_file("stock_sh.json"), root_payload)
        self.assertEqual(load_file(CODES_STATUS_FILE), root_status)
