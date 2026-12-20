"""Contract tests for the Outlook DCC-CUA driver."""

import importlib.util
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock


MODULE_PATH = Path(__file__).parents[1] / "scripts" / "outlook_cua_reply.py"
SPEC = importlib.util.spec_from_file_location("outlook_cua_reply", MODULE_PATH)
assert SPEC and SPEC.loader
driver = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(driver)


def _make_session(output_dir: Path, responses=None):
    session = object.__new__(driver.PersistentCuaSession)
    session.session_id = "outlook-cua-test"
    session.grant_id = "grant-outlook-cua-test"
    session.window_capability = "cap-1"
    session.output_dir = output_dir / session.session_id
    session.output_dir.mkdir(parents=True, exist_ok=True)
    session.response_timeout = 30.0
    session.calls = []
    queued = [] if callable(responses) else list(responses or [])

    def fake_send(method, params):
        session.calls.append((method, params))
        if callable(responses):
            return responses(method, params)
        if not queued:
            raise AssertionError("unexpected host-jsonl call: %s" % method)
        return queued.pop(0)

    session.send = fake_send
    return session


class ResponseContractTests(unittest.TestCase):
    def test_host_error_is_failure(self):
        self.assertEqual(driver.response_error({"type": "error", "code": "hard_denied", "message": "denied"}), "denied")

    def test_failed_action_is_failure(self):
        self.assertIsNotNone(driver.response_error({"type": "action_completed", "success": False, "status": "refused"}))

    def test_pending_action_is_not_replayed(self):
        self.assertIsNotNone(driver.response_error({"type": "action_completed", "success": True, "status": "pending"}))

    def test_successful_action_is_accepted(self):
        self.assertIsNone(driver.response_error({"type": "action_completed", "success": True, "status": "succeeded"}))


class SemanticTargetTests(unittest.TestCase):
    def test_windows_uia_body_editor_roles_match_profile_textbox(self):
        for role in ("Edit", "Document"):
            snapshot = {
                "observation_id": "obs-1",
                "accessibility_state_id": "state-1",
                "root": {"elements": [{
                    "element_index": 2,
                    "element_token": "dcc-wuia:snap:2",
                    "role": role,
                    "name": "Message body",
                }]},
            }
            element = driver.resolve_target(snapshot, "body_editor")
            self.assertEqual(element["element_token"], "dcc-wuia:snap:2")

    def test_reply_button_distinguishes_reply_all(self):
        snapshot = {
            "root": {"elements": [
                {"element_index": 1, "element_token": "dcc-wuia:s:1", "role": "Button", "name": "Reply"},
                {"element_index": 2, "element_token": "dcc-wuia:s:2", "role": "Button", "name": "Reply all"},
                {"element_index": 3, "element_token": "dcc-wuia:s:3", "role": "Button", "name": "全部答复"},
            ]}
        }
        element = driver.resolve_target(snapshot, "reply_button")
        self.assertEqual(element["element_index"], 1)

    def test_send_button_distinguishes_extended_send_actions(self):
        snapshot = {
            "root": {"elements": [
                {"element_index": 4, "element_token": "dcc-wuia:s:4", "role": "Button", "name": "发送"},
                {"element_index": 5, "element_token": "dcc-wuia:s:5", "role": "Button", "name": "更多发送选项"},
                {"element_index": 6, "element_token": "dcc-wuia:s:6", "role": "Button", "name": "Send later"},
            ]}
        }
        element = driver.resolve_target(snapshot, "send_button")
        self.assertEqual(element["element_token"], "dcc-wuia:s:4")

    def test_ambiguous_exact_target_fails_closed(self):
        snapshot = {"root": {"elements": [
            {"element_index": 1, "role": "Button", "name": "Send"},
            {"element_index": 2, "role": "Button", "name": "发送"},
        ]}}
        with self.assertRaises(RuntimeError):
            driver.resolve_target(snapshot, "send_button")

    def test_navigation_sent_item_and_header_are_not_sent_status(self):
        snapshot = {"root": {"elements": [
            {"element_index": 1, "role": "TreeItem", "name": "Sent Items"},
            {"element_index": 2, "role": "Text", "name": "Sent: Monday, December 21, 2026"},
            {"element_index": 3, "role": "Text", "name": "已发送：2026年12月21日"},
        ]}}
        self.assertFalse(driver.has_target(snapshot, "sent_status"))
        confirmed, _ = driver.verify_sent(snapshot)
        self.assertFalse(confirmed)

    def test_verify_sent_requires_confirmation_prefix_and_closed_compose(self):
        still_open = {"root": {"elements": [
            {"element_index": 1, "role": "Text", "name": "You replied on Mon 2026-12-21 09:00"},
            {"element_index": 2, "role": "Button", "name": "Send"},
            {"element_index": 3, "role": "Text", "name": "Sent: Mon 2026-12-21 08:00"},
        ]}}
        confirmed, reason = driver.verify_sent(still_open)
        self.assertFalse(confirmed)
        self.assertIn("compose pane", reason)

        closed_confirmed = {"root": {"elements": [
            {"element_index": 1, "role": "Text", "name": "你已在 2026/12/21 09:00 答复"},
            {"element_index": 2, "role": "Text", "name": "Sent: Mon 2026-12-21 08:00"},
        ]}}
        confirmed, _ = driver.verify_sent(closed_confirmed)
        self.assertTrue(confirmed)

    def test_focus_verification_checks_element_and_root_metadata(self):
        direct = {"root": {"elements": [
            {"element_index": 1, "element_token": "t-1", "role": "Document", "name": "Message body", "focused": True},
        ]}}
        self.assertTrue(driver.is_target_focused(direct, "body_editor"))

        via_root = {"root": {
            "focus_runtime_id": "42.7.9",
            "elements": [
                {"element_index": 1, "element_token": "t-1", "element_identity": "42.7.9", "role": "Edit", "name": "Message body", "focused": False},
            ],
        }}
        self.assertTrue(driver.is_target_focused(via_root, "body_editor"))

        unfocused = {"root": {
            "focus_runtime_id": "99.1.1",
            "focused_element": {"element_token": "t-other"},
            "elements": [
                {"element_index": 1, "element_token": "t-1", "element_identity": "42.7.9", "role": "Edit", "name": "Message body", "focused": False},
            ],
        }}
        self.assertFalse(driver.is_target_focused(unfocused, "body_editor"))


class ProtocolAndSessionTests(unittest.TestCase):
    def test_open_omits_extra_top_level_target(self):
        with tempfile.TemporaryDirectory() as tmp:
            session = _make_session(Path(tmp), [{"type": "session_opened", "window_capability": "cap-new"}])
            session.open(123, 456)
            method, params = session.calls[0]
            self.assertEqual(method, "open_session")
            self.assertNotIn("target", params)
            self.assertEqual(params["grant"]["process_id"], 123)
            self.assertEqual(params["grant"]["window_handle"], 456)

    def test_semantic_click_places_accessibility_state_id_in_params(self):
        with tempfile.TemporaryDirectory() as tmp:
            session = _make_session(Path(tmp), [{"type": "action_completed", "success": True, "status": "succeeded"}])
            snapshot = {
                "observation_id": "obs-9",
                "accessibility_state_id": "state-9",
                "root": {"elements": [{
                    "element_index": 4,
                    "element_token": "dcc-wuia:snap9:4",
                    "role": "Button",
                    "name": "发送",
                }]},
            }
            session.semantic_click(snapshot, "send_button", intent="navigate")
            method, params = session.calls[0]
            self.assertEqual(method, "execute_action")
            self.assertEqual(params["observation_id"], "obs-9")
            self.assertEqual(params["accessibility_state_id"], "state-9")
            self.assertEqual(params["action"]["element_token"], "dcc-wuia:snap9:4")
            self.assertNotIn("accessibility_state_id", params["action"])

    def test_snapshot_saves_isolated_output_and_errors_when_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            src = tmp_path / "host_capture.png"
            src.write_bytes(b"png-bytes")
            session = _make_session(tmp_path, [
                {"type": "snapshot", "observation_id": "obs-1", "_dcc_cua_binary_output": str(src)},
                {"type": "snapshot", "observation_id": "obs-2"},
            ])
            session.snapshot("01_initial.png")
            saved = session.output_dir / "01_initial.png"
            self.assertTrue(saved.is_file())
            self.assertEqual(saved.read_bytes(), b"png-bytes")
            with self.assertRaises(RuntimeError):
                session.snapshot("02_missing.png")

    def test_type_streaming_scales_and_restores_timeout(self):
        with tempfile.TemporaryDirectory() as tmp:
            seen_timeouts = []

            def responder(method, params):
                seen_timeouts.append(session.response_timeout)
                return {"type": "action_completed", "success": False, "status": "refused"}

            session = _make_session(Path(tmp), responder)
            session.response_timeout = 15.0
            with self.assertRaises(RuntimeError):
                session.type_streaming("obs-1", "x" * 1000, delay_ms=50)
            self.assertEqual(seen_timeouts, [60.0])
            self.assertEqual(session.response_timeout, 15.0)

    def test_close_terminates_and_kills_hung_process(self):
        with tempfile.TemporaryDirectory() as tmp:
            session = _make_session(Path(tmp), [{"type": "stopped"}])
            fake_proc = mock.Mock()
            fake_proc.stdin = mock.Mock()
            fake_proc.wait.side_effect = [
                subprocess.TimeoutExpired("dcc-cua", 5),
                subprocess.TimeoutExpired("dcc-cua", 2),
                0,
            ]
            session.proc = fake_proc
            session.close()
            fake_proc.terminate.assert_called_once()
            fake_proc.kill.assert_called_once()


class ArgumentContractTests(unittest.TestCase):
    def test_main_rejects_unpaired_pid_or_hwnd(self):
        for argv in (
            ["outlook_cua_reply.py", "--pid", "1", "--body", "hi"],
            ["outlook_cua_reply.py", "--hwnd", "2", "--body", "hi"],
        ):
            with mock.patch.object(sys, "argv", argv), mock.patch.object(driver, "resolve_cua_bin", return_value="dcc-cua"):
                with self.assertRaises(SystemExit) as ctx:
                    driver.main()
                self.assertEqual(ctx.exception.code, 2)

    def test_main_rejects_out_of_range_delay_ms(self):
        for delay in ("-1", "201"):
            argv = ["outlook_cua_reply.py", "--pid", "1", "--hwnd", "2", "--body", "hi", "--delay-ms", delay]
            with mock.patch.object(sys, "argv", argv):
                with self.assertRaises(SystemExit) as ctx:
                    driver.main()
                self.assertEqual(ctx.exception.code, 2)


class SendConfirmationContractTests(unittest.TestCase):
    @staticmethod
    def _compose_snapshot(obs_id, state_id, body_value="Hello", body_id="42.1", subject="Re: Hi", to="a@example.com"):
        return {
            "type": "snapshot",
            "observation_id": obs_id,
            "accessibility_state_id": state_id,
            "target": {"pid": 100, "window_id": 200},
            "root": {
                "elements": [
                    {"element_index": 0, "element_token": f"t:{obs_id}:0", "element_identity": "42.to", "role": "Edit", "name": "To", "value": to},
                    {"element_index": 1, "element_token": f"t:{obs_id}:1", "element_identity": "42.subj", "role": "Edit", "name": "Subject", "value": subject},
                    {"element_index": 2, "element_token": f"t:{obs_id}:2", "element_identity": body_id, "role": "Document", "name": "Message body", "value": body_value, "focused": True},
                    {"element_index": 3, "element_token": f"t:{obs_id}:3", "element_identity": "42.send", "role": "Button", "name": "Send"},
                    {"element_index": 4, "element_token": f"t:{obs_id}:4", "element_identity": "42.more", "role": "Button", "name": "More send options"},
                ],
            },
        }

    def test_draft_signature_rejects_unavailable_body_value(self):
        snap = self._compose_snapshot("obs-1", "state-1", body_value=None)
        with self.assertRaises(RuntimeError):
            driver.draft_signature(snap)

    def test_draft_signature_rejects_missing_or_unreadable_to_field(self):
        missing = self._compose_snapshot("obs-1", "state-1")
        missing["root"]["elements"] = [
            el for el in missing["root"]["elements"] if el.get("name") != "To"
        ]
        with self.assertRaisesRegex(RuntimeError, "semantic target 'to_field' matched 0 elements"):
            driver.draft_signature(missing)

        for value in (None, "", "   "):
            with self.subTest(to_value=value):
                snap = self._compose_snapshot("obs-1", "state-1", to=value)
                with self.assertRaisesRegex(RuntimeError, "to field value is unavailable"):
                    driver.draft_signature(snap)

    def test_draft_signature_rejects_missing_or_unreadable_subject_field(self):
        missing = self._compose_snapshot("obs-1", "state-1")
        missing["root"]["elements"] = [
            el for el in missing["root"]["elements"] if el.get("name") != "Subject"
        ]
        with self.assertRaisesRegex(RuntimeError, "semantic target 'subject_field' matched 0 elements"):
            driver.draft_signature(missing)

        snap = self._compose_snapshot("obs-1", "state-1", subject=None)
        with self.assertRaisesRegex(RuntimeError, "subject field value is unavailable"):
            driver.draft_signature(snap)

        blank_subject = self._compose_snapshot("obs-1", "state-1", subject="")
        self.assertEqual(driver.draft_signature(blank_subject)["subject_field"]["value"], "")

    def test_send_uses_fresh_observation_when_draft_matches(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            png = tmp_path / "shot.png"
            png.write_bytes(b"ok")
            snap_open = self._compose_snapshot("obs-open", "state-open", body_value="")
            snap_focus = self._compose_snapshot("obs-focus", "state-focus", body_value="")
            snap_draft = self._compose_snapshot("obs-draft", "state-draft", body_value="Hello")
            snap_after_confirm = self._compose_snapshot("obs-fresh", "state-fresh", body_value="Hello")
            snap_sent = {
                "type": "snapshot",
                "observation_id": "obs-sent",
                "accessibility_state_id": "state-sent",
                "root": {"elements": [{"element_index": 0, "role": "Text", "name": "You replied on Mon"}]},
            }
            for s in (snap_open, snap_draft, snap_sent):
                s["_dcc_cua_binary_output"] = str(png)

            session = _make_session(tmp_path, [
                {"type": "session_opened", "window_capability": "cap-1"},
                {"type": "window_state_changed", "success": True, "status": "succeeded"},
                snap_open,
                snap_open,
                {"type": "action_completed", "success": True, "status": "succeeded"},
                snap_focus,
                {"type": "action_completed", "success": True, "status": "succeeded"},
                snap_draft,
                snap_after_confirm,
                {"type": "action_completed", "success": True, "status": "succeeded"},
                snap_sent,
                {"type": "stopped"},
            ])
            session.close = mock.Mock()

            argv = [
                "outlook_cua_reply.py", "--pid", "100", "--hwnd", "200",
                "--skip-reply-click", "--body", "Hello", "--send", "--output-dir", str(tmp_path),
            ]
            with mock.patch.object(sys, "argv", argv), \
                 mock.patch.object(driver, "resolve_cua_bin", return_value="dcc-cua"), \
                 mock.patch.object(driver, "PersistentCuaSession", return_value=session), \
                 mock.patch.object(driver.time, "sleep"), \
                 mock.patch("builtins.input", return_value=""):
                self.assertEqual(driver.main(), 0)

            send_call = [params for method, params in session.calls if method == "execute_action"][-1]
            self.assertEqual(send_call["observation_id"], "obs-fresh")
            self.assertEqual(send_call["accessibility_state_id"], "state-fresh")
            self.assertEqual(send_call["action"]["element_token"], "t:obs-fresh:3")

    def test_send_aborts_if_draft_changes_during_confirmation(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            png = tmp_path / "shot.png"
            png.write_bytes(b"ok")
            snap_open = self._compose_snapshot("obs-open", "state-open", body_value="")
            snap_focus = self._compose_snapshot("obs-focus", "state-focus", body_value="")
            snap_draft = self._compose_snapshot("obs-draft", "state-draft", body_value="Hello", body_id="42.1")
            snap_switched = self._compose_snapshot("obs-fresh", "state-fresh", body_value="Hello", body_id="99.9")
            for s in (snap_open, snap_draft):
                s["_dcc_cua_binary_output"] = str(png)

            session = _make_session(tmp_path, [
                {"type": "session_opened", "window_capability": "cap-1"},
                {"type": "window_state_changed", "success": True, "status": "succeeded"},
                snap_open,
                snap_open,
                {"type": "action_completed", "success": True, "status": "succeeded"},
                snap_focus,
                {"type": "action_completed", "success": True, "status": "succeeded"},
                snap_draft,
                snap_switched,
            ])
            session.close = mock.Mock()

            argv = [
                "outlook_cua_reply.py", "--pid", "100", "--hwnd", "200",
                "--skip-reply-click", "--body", "Hello", "--send", "--output-dir", str(tmp_path),
            ]
            with mock.patch.object(sys, "argv", argv), \
                 mock.patch.object(driver, "resolve_cua_bin", return_value="dcc-cua"), \
                 mock.patch.object(driver, "PersistentCuaSession", return_value=session), \
                 mock.patch.object(driver.time, "sleep"), \
                 mock.patch("builtins.input", return_value=""):
                with self.assertRaisesRegex(RuntimeError, "active draft changed after confirmation"):
                    driver.main()

            actions = [params["action"]["action"] for method, params in session.calls if method == "execute_action"]
            self.assertEqual(actions, ["click", "type_chars"])

    def _assert_send_aborts(self, snap_draft, snap_after_confirm, error_regex):
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            png = tmp_path / "shot.png"
            png.write_bytes(b"ok")
            snap_open = self._compose_snapshot("obs-open", "state-open", body_value="")
            snap_focus = self._compose_snapshot("obs-focus", "state-focus", body_value="")
            for s in (snap_open, snap_draft):
                s["_dcc_cua_binary_output"] = str(png)

            responses = [
                {"type": "session_opened", "window_capability": "cap-1"},
                {"type": "window_state_changed", "success": True, "status": "succeeded"},
                snap_open,
                snap_open,
                {"type": "action_completed", "success": True, "status": "succeeded"},
                snap_focus,
                {"type": "action_completed", "success": True, "status": "succeeded"},
                snap_draft,
                snap_after_confirm,
            ]
            session = _make_session(tmp_path, responses)
            session.close = mock.Mock()

            argv = [
                "outlook_cua_reply.py", "--pid", "100", "--hwnd", "200",
                "--skip-reply-click", "--body", "Hello", "--send", "--output-dir", str(tmp_path),
            ]
            with mock.patch.object(sys, "argv", argv), \
                 mock.patch.object(driver, "resolve_cua_bin", return_value="dcc-cua"), \
                 mock.patch.object(driver, "PersistentCuaSession", return_value=session), \
                 mock.patch.object(driver.time, "sleep"), \
                 mock.patch("builtins.input", return_value=""):
                with self.assertRaisesRegex(RuntimeError, error_regex):
                    driver.main()

            actions = [params["action"]["action"] for method, params in session.calls if method == "execute_action"]
            self.assertEqual(actions, ["click", "type_chars"])

    def test_send_aborts_if_to_or_subject_changes_during_confirmation(self):
        cases = (
            ("to_changed", self._compose_snapshot("obs-fresh", "state-fresh", body_value="Hello", to="other@example.com")),
            ("subject_changed", self._compose_snapshot("obs-fresh", "state-fresh", body_value="Hello", subject="Re: Other")),
        )
        for label, snap_switched in cases:
            with self.subTest(case=label):
                snap_draft = self._compose_snapshot("obs-draft", "state-draft", body_value="Hello")
                self._assert_send_aborts(snap_draft, snap_switched, "active draft changed after confirmation")

    def test_send_aborts_if_to_or_subject_unavailable_during_confirmation(self):
        snap_missing_to = self._compose_snapshot("obs-fresh", "state-fresh", body_value="Hello")
        snap_missing_to["root"]["elements"] = [
            el for el in snap_missing_to["root"]["elements"] if el.get("name") != "To"
        ]
        snap_missing_subject = self._compose_snapshot("obs-fresh", "state-fresh", body_value="Hello")
        snap_missing_subject["root"]["elements"] = [
            el for el in snap_missing_subject["root"]["elements"] if el.get("name") != "Subject"
        ]
        cases = (
            ("to_missing", snap_missing_to, "semantic target 'to_field' matched 0 elements"),
            ("to_none", self._compose_snapshot("obs-fresh", "state-fresh", body_value="Hello", to=None), "to field value is unavailable"),
            ("to_blank", self._compose_snapshot("obs-fresh", "state-fresh", body_value="Hello", to="   "), "to field value is unavailable"),
            ("subject_missing", snap_missing_subject, "semantic target 'subject_field' matched 0 elements"),
            ("subject_none", self._compose_snapshot("obs-fresh", "state-fresh", body_value="Hello", subject=None), "subject field value is unavailable"),
        )
        for label, snap_after, error_regex in cases:
            with self.subTest(case=label):
                snap_draft = self._compose_snapshot("obs-draft", "state-draft", body_value="Hello")
                self._assert_send_aborts(snap_draft, snap_after, error_regex)


if __name__ == "__main__":
    unittest.main()
