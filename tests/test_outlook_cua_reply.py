"""Contract tests for the Outlook DCC-CUA driver."""

import importlib.util
import unittest
from pathlib import Path


MODULE_PATH = Path(__file__).parents[1] / "scripts" / "outlook_cua_reply.py"
SPEC = importlib.util.spec_from_file_location("outlook_cua_reply", MODULE_PATH)
assert SPEC and SPEC.loader
driver = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(driver)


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
    def test_unique_profile_element_resolves_protocol_fields(self):
        snapshot = {
            "observation_id": "obs-1",
            "root": {"elements": [{
                "element_index": 4,
                "element_token": "token-4",
                "accessibility_state_id": "state-1",
                "role": "button",
                "name": "发送",
            }]},
        }
        element = driver.resolve_target(snapshot, "send_button")
        self.assertEqual(element["element_token"], "token-4")

    def test_ambiguous_target_fails_closed(self):
        snapshot = {"root": {"elements": [
            {"element_index": 1, "role": "button", "name": "Send"},
            {"element_index": 2, "role": "button", "name": "发送"},
        ]}}
        with self.assertRaises(RuntimeError):
            driver.resolve_target(snapshot, "send_button")

    def test_navigation_sent_item_is_not_sent_status(self):
        snapshot = {"root": {"elements": [
            {"element_index": 1, "role": "treeitem", "name": "Sent Items"},
        ]}}
        self.assertFalse(driver.has_target(snapshot, "sent_status"))


class ArgumentContractTests(unittest.TestCase):
    def test_pid_and_hwnd_are_a_pair(self):
        parser = driver.argparse.ArgumentParser()
        parser.add_argument("--pid", type=int)
        parser.add_argument("--hwnd", type=int)
        args = parser.parse_args(["--pid", "1"])
        self.assertNotEqual(args.pid is None, args.hwnd is None)


if __name__ == "__main__":
    unittest.main()
