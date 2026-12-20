#!/usr/bin/env python3
"""Single-session DCC-CUA driver for Microsoft Outlook (New Outlook / Classic).

Keeps one persistent `dcc-cua host-jsonl` session open across the entire
workflow so Swarm Companion stays continuously active without flashing, streams
the reply line-by-line via `type_chars(delay_ms=25)`, and defaults to
draft-only unless `--send` is explicitly passed.
"""

from __future__ import annotations

import argparse
import json
import os
import queue
import shutil
import subprocess
import threading
import time
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

DEFAULT_ENDPOINT = r"\\.\pipe\dcc-cua-v1-session-1"
MIN_DELAY_MS = 0
MAX_DELAY_MS = 200

# dcc-cua's Windows UIA backend strips "ControlType." and emits native role
# names (e.g. "Button", "Edit", "Document", "Text", "StatusBar").
_ROLE_ALIASES = {
    "button": frozenset({"button"}),
    "textbox": frozenset({"textbox", "edit", "document"}),
    "status": frozenset({"status", "statusbar", "text"}),
}
_PROFILE_PATH = Path(__file__).resolve().parents[1] / "profiles" / "outlook" / "profile.json"
_SENT_STATUS_PREFIX_TARGETS = frozenset({"sent_status"})


def resolve_cua_bin(explicit: Optional[str]) -> str:
    if explicit:
        return explicit
    local_bin = Path(os.path.expandvars(r"%LOCALAPPDATA%\dcc-mcp\bin\dcc-cua.exe"))
    if local_bin.exists():
        return str(local_bin)
    found = shutil.which("dcc-cua")
    if found:
        return found
    raise FileNotFoundError("dcc-cua binary not found; pass --cua-bin or install dcc-cua")


class PersistentCuaSession:
    """Persistent `dcc-cua host-jsonl` client keeping one Swarm Companion alive."""

    def __init__(self, cua_bin: str, endpoint: str, output_dir: Path, response_timeout: float = 30.0) -> None:
        self.session_id = "outlook-cua-%s" % uuid.uuid4().hex
        self.output_dir = output_dir / self.session_id
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.proc = subprocess.Popen(
            [cua_bin, "host-jsonl", "--endpoint", endpoint, "--output-dir", str(self.output_dir)],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            bufsize=1,
        )
        self.response_timeout = response_timeout
        self._responses = queue.Queue()
        self._reader = threading.Thread(target=self._read_responses, daemon=True)
        self._reader.start()
        self._stderr_reader = threading.Thread(target=self._drain_stderr, daemon=True)
        self._stderr_reader.start()
        self.grant_id = f"grant-{self.session_id}"
        self.window_capability: Optional[str] = None

    def _read_responses(self) -> None:
        assert self.proc.stdout is not None
        for line in self.proc.stdout:
            try:
                self._responses.put(json.loads(line))
            except json.JSONDecodeError as exc:
                self._responses.put(RuntimeError("invalid host-jsonl response: %s" % exc))
        self._responses.put(RuntimeError("host-jsonl EOF"))

    def _drain_stderr(self) -> None:
        if self.proc.stderr:
            for _ in self.proc.stderr:
                pass

    def send(self, method: str, params: dict) -> dict:
        assert self.proc.stdin is not None and self.proc.stdout is not None
        self.proc.stdin.write(json.dumps({"method": method, "params": params}, ensure_ascii=False) + "\n")
        self.proc.stdin.flush()
        try:
            response = self._responses.get(timeout=self.response_timeout)
        except queue.Empty:
            raise RuntimeError("host-jsonl response timed out during %s" % method)
        if isinstance(response, RuntimeError):
            raise RuntimeError("%s during %s" % (response, method))
        return response

    def discover_outlook_window(self) -> Tuple[int, int, str]:
        resp = self.send("list_windows", {"on_screen_only": True})
        _raise_response_error(resp, "list_windows")
        windows = resp.get("windows") or []
        candidates = [
            w for w in windows
            if str(w.get("app_name", "")).lower() in ("olk.exe", "outlook.exe")
            and int(w.get("bounds", {}).get("width", 0)) > 300
        ]
        if not candidates:
            raise RuntimeError("No on-screen Microsoft Outlook window (olk.exe / outlook.exe) found")
        if len(candidates) > 1:
            titled = [w for w in candidates if "outlook" in str(w.get("title", "")).lower()]
            if len(titled) == 1:
                candidates = titled
            else:
                raise RuntimeError(f"Ambiguous Outlook windows ({len(candidates)} candidates); pass --pid/--hwnd")
        win = candidates[0]
        return int(win["pid"]), int(win["window_id"]), str(win.get("title", "Outlook"))

    def open(self, pid: int, hwnd: int) -> dict:
        res = self.send(
            "open_session",
            {
                "session_id": self.session_id,
                "grant": {
                    "task_grant_id": self.grant_id,
                    "application_label": "Outlook",
                    "process_id": pid,
                    "window_handle": hwnd,
                    "allow_raw_input": True,
                    "allow_clipboard_write": True,
                },
            },
        )
        _raise_response_error(res, "open_session")
        if res.get("type") != "session_opened":
            raise RuntimeError(f"open_session failed: {res}")
        self.window_capability = res["window_capability"]
        return res

    def activate(self) -> dict:
        response = self.send(
            "change_window_state",
            {
                "session_id": self.session_id,
                "task_grant_id": self.grant_id,
                "window_capability": self.window_capability,
                "operation": "activate",
            },
        )
        _raise_response_error(response, "activate")
        return response

    def snapshot(self, save_as: Optional[str] = None, max_nodes: int = 80) -> dict:
        snap = self.send(
            "snapshot",
            {
                "session_id": self.session_id,
                "task_grant_id": self.grant_id,
                "window_capability": self.window_capability,
                "max_nodes": max_nodes,
            },
        )
        _raise_response_error(snap, "snapshot")
        if save_as:
            binary_output = snap.get("_dcc_cua_binary_output")
            if not binary_output or not Path(binary_output).is_file():
                raise RuntimeError("snapshot did not produce binary output for %s" % save_as)
            destination = self.output_dir / save_as
            shutil.copy(binary_output, destination)
            if not destination.is_file():
                raise RuntimeError("failed to save snapshot %s" % save_as)
        return snap

    def semantic_click(self, snapshot: Dict[str, Any], target_id: str, intent: str = "navigate") -> dict:
        element = resolve_target(snapshot, target_id)
        action = {
            "input_kind": "semantic",
            "delivery_mode": "foreground",
            "intent": intent,
            "action": "click",
        }
        if element.get("element_token"):
            action["element_token"] = element["element_token"]
        elif element.get("element_index") is not None:
            action["element_index"] = element["element_index"]
        else:
            raise RuntimeError("semantic target %r has no element_token or element_index" % target_id)
        params: Dict[str, Any] = {
            "session_id": self.session_id,
            "task_grant_id": self.grant_id,
            "window_capability": self.window_capability,
            "observation_id": snapshot["observation_id"],
            "action": action,
        }
        state_id = snapshot.get("accessibility_state_id")
        if state_id:
            params["accessibility_state_id"] = state_id
        response = self.send("execute_action", params)
        _raise_response_error(response, "semantic_click")
        return response

    def type_streaming(self, obs_id: str, text: str, delay_ms: int = 25) -> dict:
        previous_timeout = self.response_timeout
        self.response_timeout = max(previous_timeout, len(text) * delay_ms / 1000.0 + 10.0)
        try:
            response = self.send(
                "execute_action",
                {
                    "session_id": self.session_id,
                    "task_grant_id": self.grant_id,
                    "window_capability": self.window_capability,
                    "observation_id": obs_id,
                    "action": {
                        "input_kind": "raw_input",
                        "delivery_mode": "foreground",
                        "intent": "ordinary_edit",
                        "action": "type_chars",
                        "type_chars_only": True,
                        "text": text,
                        "delay_ms": delay_ms,
                    },
                },
            )
        finally:
            self.response_timeout = previous_timeout
        _raise_response_error(response, "type_chars")
        return response

    def close(self) -> None:
        try:
            if self.window_capability:
                try:
                    self.send("stop_session", {"session_id": self.session_id})
                except RuntimeError:
                    pass
        finally:
            if self.proc.stdin:
                try:
                    self.proc.stdin.close()
                except Exception:
                    pass
            try:
                self.proc.wait(timeout=5)
            except subprocess.TimeoutExpired:
                self.proc.terminate()
                try:
                    self.proc.wait(timeout=2)
                except subprocess.TimeoutExpired:
                    self.proc.kill()
                    self.proc.wait(timeout=2)


def response_error(response: Dict[str, Any]) -> Optional[str]:
    if response.get("error") or response.get("type") == "error":
        return str(response.get("message") or response.get("error") or response)
    if response.get("code"):
        return "%s: %s" % (response["code"], response.get("message", response))
    if response.get("success") is False:
        return str(response)
    if "status" in response and response["status"] not in (None, "succeeded"):
        return str(response)
    if str(response.get("type", "")).endswith(("_failed", "_error")):
        return str(response)
    return None


def _elements(snapshot: Dict[str, Any]) -> List[Dict[str, Any]]:
    root = snapshot.get("root", {})
    elements = root.get("elements", []) if isinstance(root, dict) else []
    return [element for element in elements if isinstance(element, dict)] if isinstance(elements, list) else []


def _target_spec(target_id: str) -> Tuple[str, Tuple[str, ...]]:
    profile = json.loads(_PROFILE_PATH.read_text(encoding="utf-8"))
    for surface in profile.get("surfaces", []):
        for target in surface.get("targets", []):
            if target.get("id") == target_id:
                names = list(target.get("names", []))
                for localized in target.get("localized_names", {}).values():
                    names.extend(localized)
                return target.get("role", ""), tuple(names)
    return "", ()


def _role_matches(expected_role: str, actual_role: str) -> bool:
    expected = expected_role.strip().casefold()
    actual = actual_role.strip().casefold()
    if not expected:
        return False
    accepted = _ROLE_ALIASES.get(expected, frozenset({expected}))
    return actual in accepted


def _matching_elements(snapshot: Dict[str, Any], target_id: str) -> List[Dict[str, Any]]:
    expected_role, raw_names = _target_spec(target_id)
    names = {name.strip().casefold() for name in raw_names if name.strip()}
    if not names:
        return []
    use_prefix = target_id in _SENT_STATUS_PREFIX_TARGETS
    matches = []
    for element in _elements(snapshot):
        role = str(element.get("role", ""))
        if not _role_matches(expected_role, role):
            continue
        value = str(element.get("name", element.get("label", ""))).strip().casefold()
        if not value:
            continue
        if use_prefix:
            matched = any(value.startswith(prefix) for prefix in names)
        else:
            matched = value in names
        if matched:
            matches.append(element)
    return matches


def resolve_target(snapshot: Dict[str, Any], target_id: str) -> Dict[str, Any]:
    matches = _matching_elements(snapshot, target_id)
    if len(matches) != 1:
        raise RuntimeError("semantic target %r matched %d elements" % (target_id, len(matches)))
    return matches[0]


def has_target(snapshot: Dict[str, Any], target_id: str) -> bool:
    try:
        resolve_target(snapshot, target_id)
        return True
    except RuntimeError:
        return False


def is_target_focused(snapshot: Dict[str, Any], target_id: str) -> bool:
    element = resolve_target(snapshot, target_id)
    if element.get("focused") is True:
        return True
    root = snapshot.get("root")
    if not isinstance(root, dict):
        return False
    focused_el = root.get("focused_element")
    if isinstance(focused_el, dict):
        token = element.get("element_token")
        if token and focused_el.get("element_token") == token:
            return True
        identity = element.get("element_identity")
        if identity and focused_el.get("element_identity") == identity:
            return True
    focus_rid = root.get("focus_runtime_id")
    identity = element.get("element_identity")
    if focus_rid is not None and focus_rid != "" and identity and str(focus_rid) == str(identity):
        return True
    return False


def _element_fingerprint(element: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "element_identity": str(element.get("element_identity") or ""),
        "automation_id": str(element.get("automation_id") or ""),
        "name": str(element.get("name", element.get("label", ""))),
        "value": element.get("value"),
    }


def draft_signature(snapshot: Dict[str, Any]) -> Dict[str, Any]:
    """Capture a cross-snapshot identity and content signature for the active draft."""
    body_element = resolve_target(snapshot, "body_editor")
    if body_element.get("value") is None:
        raise RuntimeError("cannot verify reviewed draft before sending: body editor value is unavailable")
    to_element = resolve_target(snapshot, "to_field")
    to_value = to_element.get("value")
    if not isinstance(to_value, str) or not to_value.strip():
        raise RuntimeError("cannot verify reviewed draft before sending: to field value is unavailable")
    subject_element = resolve_target(snapshot, "subject_field")
    if subject_element.get("value") is None:
        raise RuntimeError("cannot verify reviewed draft before sending: subject field value is unavailable")
    send_element = resolve_target(snapshot, "send_button")
    return {
        "target": snapshot.get("target"),
        "body_editor": _element_fingerprint(body_element),
        "send_button": _element_fingerprint(send_element),
        "to_field": _element_fingerprint(to_element),
        "subject_field": _element_fingerprint(subject_element),
    }


def verify_sent(snapshot: Dict[str, Any]) -> Tuple[bool, str]:
    """Verify the compose pane closed and an explicit reply-confirmation status is present."""
    if _matching_elements(snapshot, "send_button") or _matching_elements(snapshot, "body_editor"):
        return False, "compose pane is still open"
    if not has_target(snapshot, "sent_status"):
        return False, "sent confirmation status was not found (send state unknown)"
    return True, "confirmed"


def _raise_response_error(response: Dict[str, Any], method: str) -> None:
    error = response_error(response)
    if error:
        raise RuntimeError("%s failed: %s" % (method, error))


def main() -> int:
    parser = argparse.ArgumentParser(description="Draft or send an Outlook reply via DCC-CUA.")
    parser.add_argument("--cua-bin", help="Path to dcc-cua executable")
    parser.add_argument("--endpoint", default=DEFAULT_ENDPOINT, help="Resident Host named pipe")
    parser.add_argument("--pid", type=int, help="Exact Outlook PID")
    parser.add_argument("--hwnd", type=int, help="Exact Outlook native HWND")
    parser.add_argument("--body", help="Reply text")
    parser.add_argument("--body-file", type=Path, help="Path to UTF-8 reply text file")
    parser.add_argument("--delay-ms", type=int, default=25, help="Per-chunk typing delay in ms (0-200)")
    parser.add_argument("--output-dir", type=Path, default=Path("outlook_cua_artifacts"))
    parser.add_argument("--skip-reply-click", action="store_true", help="Compose box is already open")
    parser.add_argument("--send", action="store_true", help="Click Send after drafting (default is draft-only)")
    args = parser.parse_args()

    if not (MIN_DELAY_MS <= args.delay_ms <= MAX_DELAY_MS):
        parser.error("--delay-ms must be between %d and %d" % (MIN_DELAY_MS, MAX_DELAY_MS))

    body = args.body
    if args.body_file:
        body = args.body_file.read_text(encoding="utf-8")
    if not body:
        parser.error("Provide --body or --body-file")

    if (args.pid is None) != (args.hwnd is None):
        parser.error("--pid and --hwnd must be provided together")

    cua_bin = resolve_cua_bin(args.cua_bin)
    session = PersistentCuaSession(cua_bin, args.endpoint, args.output_dir)
    try:
        pid, hwnd = args.pid, args.hwnd
        if pid is None or hwnd is None:
            pid, hwnd, title = session.discover_outlook_window()
            print(f"Discovered Outlook: pid={pid} hwnd={hwnd} title={title!r}")

        print(f"provider=dcc-cua pid={pid} hwnd={hwnd}")
        session.open(pid, hwnd)
        session.activate()
        time.sleep(0.4)

        snap0 = session.snapshot("01_initial.png")

        if not args.skip_reply_click:
            r_reply = session.semantic_click(snap0, "reply_button", intent="navigate")
            print("CLICK REPLY:", r_reply.get("type"), r_reply.get("error"))
            if response_error(r_reply):
                raise RuntimeError("reply action failed: %s" % response_error(r_reply))
            time.sleep(1.5)

        snap1 = session.snapshot("02_compose_open.png")
        if not has_target(snap1, "body_editor"):
            raise RuntimeError("reply action was not verified: compose body editor not found")

        r_focus = session.semantic_click(snap1, "body_editor", intent="ordinary_edit")
        print("CLICK BODY:", r_focus.get("type"), r_focus.get("error"))
        time.sleep(0.3)

        snap2 = session.snapshot()
        if not is_target_focused(snap2, "body_editor"):
            raise RuntimeError("body focus was not verified: compose body editor is not focused")
        obs2 = snap2["observation_id"]
        r_type = session.type_streaming(obs2, body, delay_ms=args.delay_ms)
        print("TYPE STREAM:", r_type.get("type"), r_type.get("error"))
        if response_error(r_type):
            raise RuntimeError("body entry failed: %s" % response_error(r_type))
        time.sleep(0.6)

        snap3 = session.snapshot("03_drafted.png")
        print(f"Draft captured at {session.output_dir / '03_drafted.png'}")

        if args.send:
            reviewed_draft = draft_signature(snap3)
            print("Review the draft screenshot and press Enter to confirm sending this draft.")
            input()
            snap_send = session.snapshot()
            current_draft = draft_signature(snap_send)
            if current_draft != reviewed_draft:
                raise RuntimeError("send aborted: active draft changed after confirmation")
            r_send = session.semantic_click(snap_send, "send_button", intent="navigate")
            print("CLICK SEND:", r_send.get("type"), r_send.get("error"))
            if response_error(r_send):
                raise RuntimeError("send action failed: %s" % response_error(r_send))
            time.sleep(2.5)
            sent_snapshot = session.snapshot("04_sent.png")
            confirmed, reason = verify_sent(sent_snapshot)
            if not confirmed:
                raise RuntimeError("send was not verified: %s" % reason)
            print(f"Sent verification captured at {session.output_dir / '04_sent.png'}")
        return 0
    finally:
        session.close()


if __name__ == "__main__":
    raise SystemExit(main())
