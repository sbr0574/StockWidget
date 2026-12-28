"""对模拟网络故障只推进时钟，不发出真实请求。"""

from datetime import datetime, timedelta, timezone
from email.utils import format_datetime
import unittest
from unittest.mock import patch

import requests

from stockwidget.data.network_errors import RequestBackoff, retry_after_seconds
from stockwidget.data.quotes import QuoteRetries, fetch_quote_result, request_quote_details


def _http(status, retry=None):
    response = requests.Response()
    response.status_code = status
    if retry is not None:
        response.headers["Retry-After"] = retry
    return requests.HTTPError("private URL", response=response)


class RequestBackoffTests(unittest.TestCase):
    def setUp(self):
        self.clock = self.enterContext(patch("stockwidget.data.network_errors.monotonic", return_value=10.0))
        self.enterContext(patch("stockwidget.data.network_errors.uniform", return_value=1))
        self.retry = RequestBackoff()

    def test_recognizes_http_date_seconds_and_invalid_values(self):
        now = datetime(2026, 12, 28, 10, tzinfo=timezone.utc)
        with patch("stockwidget.data.network_errors.datetime") as dt:
            dt.now.return_value = now
            for value, expected in ((format_datetime(now + timedelta(seconds=57), usegmt=True), 57),
                                    (format_datetime(now - timedelta(hours=1), usegmt=True), 0),
                                    (" 90 ", 90), ("-1", 0), ("abc", 0), ("", 0), (None, 0)):
                with self.subTest(value=value):
                    self.assertEqual(retry_after_seconds(_http(503, value).response), expected)

    def test_rate_limit_cannot_be_overridden_and_success_restores_normal_cadence(self):
        retry = self.retry
        retry.failed(_http(429, "900"))
        self.clock.return_value += 899
        retry.reset()
        self.assertFalse(retry.ready)
        self.assertFalse(retry.can_retry)
        self.clock.return_value += 1
        self.assertTrue(retry.ready)
        retry.reset()
        self.assertFalse(retry.can_retry)
        retry.failed(requests.Timeout())
        self.clock.return_value += 5
        self.assertTrue(retry.ready)

    def test_temporary_failures_back_off_with_cap_and_permanent_failures_require_manual_reset(self):
        for delay in (5, 10, 20, 40, 80, 160, 300, 300, 300):
            self.retry.failed(_http(503))
            self.clock.return_value += delay - 1
            self.assertFalse(self.retry.ready)
            self.clock.return_value += 1
            self.assertTrue(self.retry.ready)
        for error in (_http(403), _http(401), _http(404), requests.exceptions.SSLError()):
            self.retry.failed(error)
            self.clock.return_value += 24 * 3600
            self.assertTrue(self.retry.paused)
            self.assertFalse(self.retry.ready)
            self.assertTrue(self.retry.can_retry)
            self.retry.reset()
            self.assertTrue(self.retry.ready)

    def test_retry_after_stops_remaining_batches_and_preserves_live_rows(self):
        codes = {str(i): {"code": str(i), "market": "sh"} for i in range(250)}
        ok = {"0": {"current_price": 5}}
        for status in (429, 503):
            with self.subTest(status=status), patch(
                "stockwidget.data.quotes._request_batch", side_effect=[ok, _http(status, "70")]
            ) as fetch:
                self.assertEqual(fetch_quote_result(codes, retry=self.retry), (True, ok, None))
                self.assertEqual(fetch.call_count, 2)
                self.assertFalse(self.retry.ready)
                self.clock.return_value += 70
                self.assertTrue(self.retry.ready)
                fetch.side_effect = [ok, ok, ok]
                self.assertEqual(fetch_quote_result(codes, retry=self.retry), (True, ok, None))
                self.assertFalse(self.retry.can_retry)

    def test_optional_services_fail_independently(self):
        retries = QuoteRetries()
        instrument = {"code": "600000", "market": "sh"}
        with patch("stockwidget.data.quotes._quote_text", side_effect=[_http(403), "", "", _http(429, "60")]) as get:
            for _ in range(4):
                request_quote_details(instrument, retries=retries)
            self.assertEqual(get.call_count, 4)
            self.assertTrue(retries.snapshots.ready)
            self.assertTrue(retries.fundamentals.paused)
            self.assertFalse(retries.activity.ready)
            self.assertTrue(all("qt.gtimg.cn" in call.args[0] for call in get.call_args_list[1:]))
            retries.reset()
            self.assertTrue(retries.fundamentals.ready)
            self.assertFalse(retries.activity.ready)
