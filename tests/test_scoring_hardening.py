import base64
import http.client
import importlib.util
import json
import tempfile
import threading
import unittest
from pathlib import Path
from unittest import mock
from urllib.error import HTTPError
from urllib.request import Request, urlopen


ROOT = Path(__file__).resolve().parents[1]
CORE_PATH = ROOT / "任务评分大屏（教师端）" / "score_core.py"
SPEC = importlib.util.spec_from_file_location("teacher_score_core", CORE_PATH)
core = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(core)
BUNDLE_PATH = ROOT / "湿地候鸟家园（上机任务）12.21--PPT模拟（学生端）" / "score_core.py"
BUNDLE_SPEC = importlib.util.spec_from_file_location("bundled_student_score_core", BUNDLE_PATH)
bundled_core = importlib.util.module_from_spec(BUNDLE_SPEC)
BUNDLE_SPEC.loader.exec_module(bundled_core)


class UploadPathTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.old_data_dir = core.DATA_DIR
        core.DATA_DIR = Path(self.temp.name)

    def tearDown(self):
        core.DATA_DIR = self.old_data_dir
        self.temp.cleanup()

    def test_rejects_absolute_drive_unc_and_traversal_paths(self):
        bad_names = (
            r"C:\evil\file.docx", r"D:evil.docx", r"\\server\share\file.docx",
            "/tmp/evil.docx", "../evil.docx", "class/../../evil.docx",
        )
        for name in bad_names:
            with self.subTest(name=name), self.assertRaises(ValueError):
                core.save_uploaded_files([{"name": name, "data": base64.b64encode(b"x").decode()}])
        self.assertFalse((Path(self.temp.name).parent / "evil.docx").exists())

    def test_keeps_safe_folder_uploads_nested(self):
        staging = core.save_uploaded_files([{
            "name": "class-1/student-1/work.docx",
            "data": base64.b64encode(b"safe").decode(),
        }])
        self.assertEqual((staging / "class-1" / "student-1" / "work.docx").read_bytes(), b"safe")


class BundledCoreTests(unittest.TestCase):
    def test_student_bundle_needs_no_token_and_rejects_absolute_paths(self):
        temp = tempfile.TemporaryDirectory()
        try:
            old_values = {
                name: getattr(bundled_core, name)
                for name in ("DATA_DIR", "ADDR_FILE", "PENDING_FILE")
            }
            data_dir = Path(temp.name)
            bundled_core.DATA_DIR = data_dir
            bundled_core.ADDR_FILE = data_dir / "teacher_addr.txt"
            bundled_core.PENDING_FILE = data_dir / "pending.json"
            with mock.patch.dict("os.environ", {}, clear=True):
                client = bundled_core.TeacherClient()
            self.assertFalse(hasattr(client, "submission_token"))
            with self.assertRaises(ValueError):
                bundled_core.save_uploaded_files([{
                    "name": r"C:\evil\student.docx",
                    "data": base64.b64encode(b"bad").decode(),
                }])
        finally:
            for name, value in old_values.items():
                setattr(bundled_core, name, value)
            temp.cleanup()


class QueueFlushTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.old_pending = core.PENDING_FILE
        core.PENDING_FILE = Path(self.temp.name) / "pending.json"
        self.client = core.TeacherClient()
        self.client.addr = "teacher:8899"
        self.client.ping = lambda addr, timeout=1.0: True

    def tearDown(self):
        core.PENDING_FILE = self.old_pending
        self.temp.cleanup()

    def test_flush_preserves_events_queued_during_post(self):
        self.client._queue({"event": "old"})
        entered_post = threading.Event()
        continue_post = threading.Event()
        sent = []

        def fake_post(url, payload, timeout=2.5, headers=None):
            sent.append(payload)
            entered_post.set()
            self.assertTrue(continue_post.wait(3))
            return {"ok": True}

        with mock.patch.object(core, "http_post", side_effect=fake_post):
            worker = threading.Thread(target=self.client.flush)
            worker.start()
            self.assertTrue(entered_post.wait(3))
            self.client._queue({"event": "new"})
            continue_post.set()
            worker.join(3)
            self.assertFalse(worker.is_alive())

        queued = json.loads(core.PENDING_FILE.read_text(encoding="utf-8"))
        self.assertEqual([item["event"] for item in queued], ["new"])
        self.assertEqual([item["event"] for item in sent], ["old"])
        self.assertNotIn("_queue_id", sent[0])

    def test_flush_keeps_only_failed_items(self):
        self.client._queue({"event": "retry"})
        self.client._queue({"event": "success"})

        def fake_post(url, payload, timeout=2.5, headers=None):
            if payload["event"] == "retry":
                raise OSError("temporary network failure")
            return {"ok": True}

        with mock.patch.object(core, "http_post", side_effect=fake_post):
            self.client.flush()

        queued = json.loads(core.PENDING_FILE.read_text(encoding="utf-8"))
        self.assertEqual([item["event"] for item in queued], ["retry"])


class PersistenceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.old_state_file = core.TEACHER_STATE_FILE
        self.old_rules_file = core.TASK_RULES_FILE
        core.TEACHER_STATE_FILE = Path(self.temp.name) / "teacher_state.json"
        core.TASK_RULES_FILE = Path(self.temp.name) / "task_rules.json"

    def tearDown(self):
        core.TEACHER_STATE_FILE = self.old_state_file
        core.TASK_RULES_FILE = self.old_rules_file
        self.temp.cleanup()

    def test_failed_load_does_not_overwrite_recoverable_state_or_rules(self):
        for path in (core.TEACHER_STATE_FILE, core.TASK_RULES_FILE):
            path.write_text("{broken", encoding="utf-8")
        with self.assertLogs(level="ERROR"):
            state = core.TeacherState()
        for path, save in ((core.TEACHER_STATE_FILE, state.save),
                           (core.TASK_RULES_FILE, state.save_rules)):
            before = path.read_bytes()
            with self.subTest(path=path), self.assertRaises(RuntimeError):
                save()
            self.assertEqual(path.read_bytes(), before)

    def test_write_failures_are_reported(self):
        state = core.TeacherState()
        with mock.patch.object(core, "_write_json_atomic", side_effect=OSError("disk full")):
            with self.assertRaisesRegex(OSError, "disk full"):
                state.save()
            with self.assertRaisesRegex(OSError, "disk full"):
                state.save_rules()


class HandlerTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.old_state_file = core.TEACHER_STATE_FILE
        self.old_rules_file = core.TASK_RULES_FILE
        core.TEACHER_STATE_FILE = Path(self.temp.name) / "teacher_state.json"
        core.TASK_RULES_FILE = Path(self.temp.name) / "task_rules.json"
        self.state = core.TeacherState()
        self.state.teacher_network = core.ipaddress.IPv4Network("127.0.0.0/8")
        self.state.roster = [{"序号": "1", "姓名": "张三"}]
        self.state.save = lambda: None
        self.server = core.ThreadingHTTPServer(
            ("127.0.0.1", 0), core.bind_handler(core.TeacherHandler, state=self.state)
        )
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()
        self.base = "http://127.0.0.1:%s" % self.server.server_address[1]

    def tearDown(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(3)
        core.TEACHER_STATE_FILE = self.old_state_file
        core.TASK_RULES_FILE = self.old_rules_file
        self.temp.cleanup()

    def request(self, method, path, body=b"", headers=None):
        request = Request(self.base + path, data=body if method == "POST" else None,
                          headers=headers or {}, method=method)
        try:
            with urlopen(request, timeout=3) as response:
                return response.status, json.loads(response.read().decode("utf-8"))
        except HTTPError as exc:
            return exc.code, json.loads(exc.read().decode("utf-8"))

    def test_local_teacher_routes_and_same_subnet_events_need_no_tokens(self):
        status, state = self.request("GET", "/api/state")
        self.assertEqual(status, 200)
        self.assertIn("rows", state)
        status, _ = self.request("GET", "/api/rules")
        self.assertEqual(status, 200)

        event = json.dumps({
            "type": "score", "sid": "1", "name": "张三",
            "task": "test", "score": 8, "total": 10,
        }).encode("utf-8")
        status, _ = self.request("POST", "/api/event", event,
                                 {"Content-Type": "application/json"})
        self.assertEqual(status, 200)
        self.assertEqual(len(self.state.events), 1)

        status, result = self.request("POST", "/api/clear", b"{}",
                                      {"Content-Type": "application/json"})
        self.assertEqual(status, 200)
        self.assertTrue(result["ok"])
        self.assertFalse(self.state.events)

    def test_event_rejected_outside_teacher_subnet(self):
        self.state.teacher_network = core.ipaddress.IPv4Network("192.168.1.0/24")
        event = json.dumps({
            "type": "score", "sid": "1", "name": "张三",
            "task": "test", "score": 8, "total": 10,
        }).encode("utf-8")
        status, result = self.request("POST", "/api/event", event,
                                     {"Content-Type": "application/json"})
        self.assertEqual(status, 403)
        self.assertIn("网段", result["error"])
        self.assertFalse(self.state.events)

    def test_subnet_match_uses_network_mask_not_octet_prefix(self):
        network = core.ipaddress.IPv4Network("192.168.0.0/23")
        self.assertTrue(core.is_on_teacher_subnet("192.168.1.240", network))
        self.assertFalse(core.is_on_teacher_subnet("192.168.2.1", network))
        self.assertFalse(core.is_on_teacher_subnet("not-an-ip", network))

    def test_detects_the_default_route_interface_subnet(self):
        with mock.patch.object(core, "local_lan_ip", return_value="192.168.1.100"), \
             mock.patch.object(core, "lan_interfaces",
                               return_value=[("192.168.1.100", "255.255.255.0")]):
            self.assertEqual(core.teacher_lan_network(),
                             core.ipaddress.IPv4Network("192.168.1.0/24"))

    def test_admin_routes_reject_non_loopback_callers(self):
        with mock.patch.object(core, "is_loopback_address", return_value=False):
            status, _ = self.request("GET", "/api/state")
            self.assertEqual(status, 403)
            status, _ = self.request("POST", "/api/clear", b"{}",
                                     {"Content-Type": "application/json"})
            self.assertEqual(status, 403)

    def test_request_body_limit_and_invalid_content_length(self):
        headers = {"Content-Type": "application/json"}
        exact_limit = b"{}" + b" " * (core.MAX_JSON_BODY - 2)
        status, _ = self.request("POST", "/api/clear", exact_limit, headers)
        self.assertEqual(status, 200)

        status, _ = self.request("POST", "/api/clear", b" " * (core.MAX_JSON_BODY + 1), headers)
        self.assertEqual(status, 413)

        for content_length, expected in (("-1", 400), ("+1", 400), ("nope", 400),
                                         ("99999999999999999999999999999", 413)):
            connection = http.client.HTTPConnection(
                "127.0.0.1", self.server.server_address[1], timeout=3
            )
            connection.putrequest("POST", "/api/clear")
            connection.putheader("Content-Type", "application/json")
            connection.putheader("Content-Length", content_length)
            connection.endheaders()
            response = connection.getresponse()
            response.read()
            connection.close()
            with self.subTest(content_length=content_length):
                self.assertEqual(response.status, expected)

    def test_oversized_body_is_rejected_without_reading(self):
        handler = mock.Mock()
        handler.headers = {"Content-Length": str(core.MAX_JSON_BODY + 1)}
        handler._send = mock.Mock()
        result = core.read_json_request(handler)
        self.assertIsNone(result)
        handler.rfile.read.assert_not_called()
        handler._send.assert_called_once()
        self.assertEqual(handler._send.call_args.kwargs["status"], 413)

    def test_malformed_json_is_rejected(self):
        status, _ = self.request(
            "POST", "/api/clear", b"{bad",
            {"Content-Type": "application/json"},
        )
        self.assertEqual(status, 400)

    def test_persistence_failure_returns_http_error_not_success(self):
        self.state.save = mock.Mock(side_effect=OSError("disk full"))
        with self.assertLogs(level="ERROR"):
            status, result = self.request(
                "POST", "/api/clear", b"{}",
                {"Content-Type": "application/json"},
            )
        self.assertEqual(status, 500)
        self.assertFalse(result["ok"])
        self.assertIn("disk full", result["error"])


if __name__ == "__main__":
    unittest.main()
