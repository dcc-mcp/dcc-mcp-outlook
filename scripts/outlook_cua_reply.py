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
import sys
import threading
import time
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

DEFAULT_ENDPOINT = r"\\.\pipe\dcc-cua-v1-session-1"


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
        output_dir.mkdir(parents=True, exist_ok=True)
        self.output_dir = output_dir
        self.proc = subprocess.Popen(
            [cua_bin, "host-jsonl", "--endpoint", endpoint, "--output-dir", str(output_dir)],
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
        self.session_id = f"outlook-cua-{int(time.time())}"
        self.grant_id = f"grant-{self.session_id}"
        self.window_capability: Optional[str] = None

    def _read_responses(self) -> None:
        assert self.proc.stdout is not None
        for line in self.proc.stdout:
            try:
                self._responses.put(json.loads(line))
            except json.JSONDecodeError as exc:
                self._responses.put(RuntimeError("invalid host-jsonl response: %s" % exc))
        stderr = self.proc.stderr.read() if self.proc.stderr else ""
        self._responses.put(RuntimeError("host-jsonl EOF: %s" % stderr.strip()))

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
        resp = self.send("list_windows", {"on_screen": True})
        windows = resp.get("windows") or []
        candidates = [
            w for w in windows
            if str(w.get("app_name", "")).lower() in ("olk.exe", "outlook.exe")
            and int(w.get("bounds", {}).get("width", 0)) > 300
        ]
        if not candidates:
            raise RuntimeError("No on-screen Microsoft Outlook window (olk.exe / outlook.exe) found")
        if len(candidates) > 1:
            # Prefer a window whose title mentions Outlook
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
                "target": {"pid": pid, "window_id": hwnd},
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
        if res.get("type") != "session_opened":
            raise RuntimeError(f"open_session failed: {res}")
        self.window_capability = res["window_capability"]
        return res

    def activate(self) -> dict:
        return self.send(
            "change_window_state",
            {
                "session_id": self.session_id,
                "task_grant_id": self.grant_id,
                "window_capability": self.window_capability,
                "operation": "activate",
            },
        )

    def snapshot(self, save_as: Optional[str] = None, max_elements: int = 80) -> dict:
        snap = self.send(
            "snapshot",
            {
                "session_id": self.session_id,
                "task_grant_id": self.grant_id,
                "window_capability": self.window_capability,
                "max_elements": max_elements,
            },
        )
        if save_as and snap.get("_dcc_cua_binary_output"):
            shutil.copy(snap["_dcc_cua_binary_output"], self.output_dir / save_as)
        return snap

    def semantic_click(self, obs_id: str, target_id: str, intent: str = "navigate") -> dict:
        return self.send(
            "execute_action",
            {
                "session_id": self.session_id,
                "task_grant_id": self.grant_id,
                "window_capability": self.window_capability,
                "observation_id": obs_id,
                "action": {
                    "input_kind": "semantic",
                    "delivery_mode": "foreground",
                    "intent": intent,
                    "action": "click",
                    "target_id": target_id,
                },
            },
        )

    def click(self, obs_id: str, cs: dict, x: float, y: float, intent: str = "navigate") -> dict:
        return self.send(
            "execute_action",
            {
                "session_id": self.session_id,
                "task_grant_id": self.grant_id,
                "window_capability": self.window_capability,
                "observation_id": obs_id,
                "action": {
                    "input_kind": "raw_input",
                    "delivery_mode": "foreground",
                    "intent": intent,
                    "action": "click",
                    "x": x,
                    "y": y,
                    "observation_width": cs["width"],
                    "observation_height": cs["height"],
                },
            },
        )

    def type_streaming(self, obs_id: str, text: str, delay_ms: int = 25) -> dict:
        return self.send(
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
                    "text": text,
                    "delay_ms": delay_ms,
                },
            },
        )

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
    if response.get("error"):
        return str(response["error"])
    if str(response.get("type", "")).endswith(("_failed", "_error")):
        return str(response)
    return None


def has_target(snapshot: Dict[str, Any], target_id: str, names: Tuple[str, ...] = ()) -> bool:
    if isinstance(snapshot, dict):
        if snapshot.get("id") == target_id or snapshot.get("target_id") == target_id:
            return True
        value = str(snapshot.get("name", snapshot.get("label", ""))).casefold()
        if value and any(name.casefold() in value for name in names):
            return True
        return any(has_target(value, target_id, names) for value in snapshot.values())
    if isinstance(snapshot, list):
        return any(has_target(value, target_id, names) for value in snapshot)
    return False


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

    body = args.body
    if args.body_file:
        body = args.body_file.read_text(encoding="utf-8")
    if not body:
        parser.error("Provide --body or --body-file")

    cua_bin = resolve_cua_bin(args.cua_bin)
    if (args.pid is None) != (args.hwnd is None):
        parser.error("--pid and --hwnd must be provided together")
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
        obs0, cs0 = snap0["observation_id"], snap0["coordinate_space"]

        if not args.skip_reply_click:
            r_reply = session.semantic_click(obs0, "reply_button", intent="navigate")
            print("CLICK REPLY:", r_reply.get("type"), r_reply.get("error"))
            if response_error(r_reply):
                raise RuntimeError("reply action failed: %s" % response_error(r_reply))
            time.sleep(1.5)

        snap1 = session.snapshot("02_compose_open.png")
        obs1, cs1 = snap1["observation_id"], snap1["coordinate_space"]
        if not has_target(snap1, "body_editor", ("message body", "邮件正文")):
            raise RuntimeError("reply action was not verified: compose body editor not found")

        # Focus body editor
        bx, by = round(cs1["width"] * 0.351), round(cs1["height"] * 0.615)
        r_focus = session.click(obs1, cs1, bx, by, intent="ordinary_edit")
        print("CLICK BODY:", r_focus.get("type"), r_focus.get("error"))
        time.sleep(0.3)

        snap2 = session.snapshot()
        obs2 = snap2["observation_id"]
        r_type = session.type_streaming(obs2, body, delay_ms=args.delay_ms)
        print("TYPE STREAM:", r_type.get("type"), r_type.get("error"))
        if response_error(r_type):
            raise RuntimeError("body entry failed: %s" % response_error(r_type))
        time.sleep(0.6)

        snap3 = session.snapshot("03_drafted.png")
        obs3, cs3 = snap3["observation_id"], snap3["coordinate_space"]
        print(f"Draft captured at {args.output_dir / '03_drafted.png'}")

        if args.send:
            print("Review 03_drafted.png and press Enter to confirm sending this draft.")
            input()
            r_send = session.semantic_click(obs3, "send_button", intent="navigate")
            print("CLICK SEND:", r_send.get("type"), r_send.get("error"))
            if response_error(r_send):
                raise RuntimeError("send action failed: %s" % response_error(r_send))
            time.sleep(2.5)
            sent_snapshot = session.snapshot("04_sent.png")
            if not has_target(sent_snapshot, "sent_status", ("you replied on", "sent", "已发送", "你已在")):
                raise RuntimeError("send was not verified: sent status was not found")
            print(f"Sent verification captured at {args.output_dir / '04_sent.png'}")
        return 0
    finally:
        session.close()


if __name__ == "__main__":
    raise SystemExit(main())
