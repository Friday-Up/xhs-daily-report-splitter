import json
import unittest
from datetime import datetime, timezone, timedelta
from pathlib import Path
from unittest.mock import patch

import usage_reporter


class _FakeResponse:
    def __init__(self, body=b'{"code":0,"data":{"accepted":1,"duplicated":0,"rejected":0}}'):
        self._body = body

    def read(self):
        return self._body

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False


def make_reporter(**overrides):
    kwargs = dict(
        endpoint="http://example.test/events",
        token="t",
        user_name="tester",
        session_id="s" * 32,
        id_factory=lambda: "e" * 32,
        now_func=lambda: datetime(2026, 7, 27, 12, 0, 0, tzinfo=timezone(timedelta(hours=8))),
    )
    kwargs.update(overrides)
    return usage_reporter.UsageReporter(**kwargs)


class UsageReporterTests(unittest.TestCase):
    def test_build_event_required_and_optional_fields(self):
        reporter = make_reporter()
        event = reporter.build_event(
            tool_code="split",
            action="task_finish",
            task_id="split-1",
            item_count=17,
            success_count=17,
            fail_count=0,
            duration_ms=1234,
            status="success",
            extra={"source_file": "a.xlsx"},
        )
        self.assertEqual(event["event_id"], "e" * 32)
        self.assertEqual(event["event_time"], "2026-07-27T12:00:00+08:00")
        self.assertEqual(event["app_name"], "xhs-daily-report-splitter")
        self.assertEqual(event["tool_code"], "split")
        self.assertEqual(event["action"], "task_finish")
        self.assertEqual(event["user_name"], "tester")
        self.assertEqual(event["item_count"], 17)
        self.assertEqual(event["extra"], {"source_file": "a.xlsx"})

    def test_build_event_omits_none_optionals(self):
        reporter = make_reporter()
        event = reporter.build_event(tool_code="split", action="task_start")
        for key in ("task_id", "item_count", "success_count", "fail_count", "duration_ms", "status", "extra"):
            self.assertNotIn(key, event)

    def test_event_time_matches_backend_offsetdatetime_format(self):
        import re
        reporter = make_reporter(now_func=None)
        event = reporter.build_event(tool_code="split", action="task_start")
        # OffsetDateTime.parse 兼容：ISO-8601 带时区偏移
        self.assertRegex(
            event["event_time"],
            re.compile(r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}[+-]\d{2}:\d{2}$"),
        )

    def test_send_disabled_without_token(self):
        calls = []
        reporter = make_reporter(token="", urlopen=lambda *a, **k: calls.append(a))
        self.assertFalse(reporter.send_event(tool_code="split", action="task_start"))
        self.assertEqual(calls, [])

    def test_send_disabled_when_flag_off(self):
        calls = []
        reporter = make_reporter(enabled=False, urlopen=lambda *a, **k: calls.append(a))
        self.assertFalse(reporter.send_event(tool_code="split", action="task_start"))
        self.assertEqual(calls, [])

    def test_send_posts_payload_and_headers(self):
        captured = {}

        def fake_urlopen(request, timeout):
            captured["url"] = request.full_url
            captured["auth"] = request.headers.get("Authorization")
            captured["type"] = request.headers.get("Content-type")
            captured["body"] = json.loads(request.data.decode("utf-8"))
            captured["timeout"] = timeout
            return _FakeResponse()

        reporter = make_reporter(urlopen=fake_urlopen, timeout_seconds=3.5)
        ok = reporter.send_event(tool_code="split", action="task_start", status="started")

        self.assertTrue(ok)
        self.assertEqual(captured["url"], "http://example.test/events")
        self.assertEqual(captured["auth"], "Bearer t")
        self.assertEqual(captured["type"], "application/json")
        self.assertEqual(captured["timeout"], 3.5)
        events = captured["body"]["events"]
        self.assertEqual(len(events), 1)
        self.assertEqual(events[0]["tool_code"], "split")

    def test_send_returns_false_on_network_error(self):
        def boom(request, timeout):
            raise OSError("network down")

        reporter = make_reporter(urlopen=boom)
        self.assertFalse(reporter.send_event(tool_code="split", action="task_start"))

    def test_send_returns_false_when_server_rejects(self):
        reporter = make_reporter(
            urlopen=lambda *a, **k: _FakeResponse(b'{"data":{"accepted":0,"rejected":1}}')
        )
        self.assertFalse(reporter.send_event(tool_code="split", action="task_start"))

    def test_load_dotenv_reads_values_once(self):
        with patch.dict("os.environ", {}, clear=True):
            usage_reporter._dotenv_loaded = False
            tmp = Path("/tmp/xhs_usage_test.env")
            tmp.write_text('XHS_USAGE_EVENT_TOKEN="abc"\n# comment\nBADLINE\n', encoding="utf-8")
            usage_reporter.load_dotenv(tmp)
            import os
            self.assertEqual(os.environ.get("XHS_USAGE_EVENT_TOKEN"), "abc")
            usage_reporter._dotenv_loaded = False
            tmp.unlink()

    def test_create_reporter_defaults_disabled_without_token(self):
        # _dotenv_loaded=True 使 create_usage_reporter 跳过读取真实 .env，
        # 模拟“无 .env、无环境变量”的干净环境
        with patch.dict("os.environ", {}, clear=True):
            usage_reporter._dotenv_loaded = True
            reporter = usage_reporter.create_usage_reporter()
            self.assertFalse(reporter.send_event(tool_code="split", action="task_start"))
            usage_reporter._dotenv_loaded = False


if __name__ == "__main__":
    unittest.main()
