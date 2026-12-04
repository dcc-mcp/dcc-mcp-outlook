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
import shutil
import subprocess
import sys
import time
from pathlib import Path

DEFAULT_ENDPOINT = r"\\.\pipe\dcc-cua-v1-session-1"


def resolve_cua_bin(explicit: str | None) -> str:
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

    def __init__(self, cua_bin: str, endpoint: str, output_dir: Path) -> None:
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
        self.session_id = f"outlook-cua-{int(time.time())}"
        self.grant_id = f"grant-{self.session_id}"
        self.window_capability: str | None = None

    def send(self, method: str, params: dict) -> dict:
        assert self.proc.stdin is not None and self.proc.stdout is not None
        self.proc.stdin.write(json.dumps({"method": method, "params": params}, ensure_ascii=False) + "\n")
        self.proc.stdin.flush()
        line = self.proc.stdout.readline()
        if not line:
            stderr = self.proc.stderr.read() if self.proc.stderr else ""
            raise RuntimeError(f"host-jsonl EOF during {method}: {stderr}")
        return json.loads(line)

    def discover_outlook_window(self) -> tuple[int, int, str]:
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

    def snapshot(self, save_as: str | None = None, max_elements: int = 80) -> dict:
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
                self.send("stop_session", {"session_id": self.session_id})
        finally:
            if self.proc.stdin:
                try:
                    self.proc.stdin.close()
                except Exception:
                    pass
            self.proc.wait(timeout=5)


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
            # Bottom-left Reply button in New Outlook reading pane (proportional coords)
            rx, ry = round(cs0["width"] * 0.285), round(cs0["height"] * 0.474)
            r_reply = session.click(obs0, cs0, rx, ry, intent="navigate")
            print("CLICK REPLY:", r_reply.get("type"), r_reply.get("error"))
            time.sleep(1.5)

        snap1 = session.snapshot("02_compose_open.png")
        obs1, cs1 = snap1["observation_id"], snap1["coordinate_space"]

        # Focus body editor
        bx, by = round(cs1["width"] * 0.351), round(cs1["height"] * 0.615)
        r_focus = session.click(obs1, cs1, bx, by, intent="ordinary_edit")
        print("CLICK BODY:", r_focus.get("type"), r_focus.get("error"))
        time.sleep(0.3)

        snap2 = session.snapshot()
        obs2 = snap2["observation_id"]
        r_type = session.type_streaming(obs2, body, delay_ms=args.delay_ms)
        print("TYPE STREAM:", r_type.get("type"), r_type.get("error"))
        time.sleep(0.6)

        snap3 = session.snapshot("03_drafted.png")
        obs3, cs3 = snap3["observation_id"], snap3["coordinate_space"]
        print(f"Draft captured at {args.output_dir / '03_drafted.png'}")

        if args.send:
            sx, sy = round(cs3["width"] * 0.263), round(cs3["height"] * 0.491)
            r_send = session.click(obs3, cs3, sx, sy, intent="navigate")
            print("CLICK SEND:", r_send.get("type"), r_send.get("error"))
            time.sleep(2.5)
            session.snapshot("04_sent.png")
            print(f"Sent verification captured at {args.output_dir / '04_sent.png'}")
        return 0
    finally:
        session.close()


if __name__ == "__main__":
    raise SystemExit(main())
