---
name: dcc-outlook-cua
description: >-
  Draft and reply to emails in Microsoft Outlook (New Outlook olk.exe WebView2,
  Classic Outlook OUTLOOK.EXE, and Outlook Web) via DCC-CUA with a single
  persistent Swarm Companion session, visible line-by-line typing, and strict
  draft-before-send confirmation boundaries.
license: MIT
metadata:
  dcc-mcp:
    dcc: outlook
    layer: application
    version: "0.1.0"
    tags: "outlook, email, mail, dcc-cua, swarm-companion, draft, reply"
---

# DCC-MCP Outlook (CUA Route)

Control local Microsoft Outlook sessions through **DCC-CUA** without requiring
COM/VSTO (unavailable in New Outlook `olk.exe`) or Microsoft Graph tenant admin
consent.

## Supported Outlook Hosts

| Host | Process / Origin | Preferred Route |
| :--- | :--- | :--- |
| **New Outlook (Windows)** | `olk.exe` (WebView2) | `dcc-cua` profile `outlook` → WebView2/UIA + exact-window pixels & `type_chars(delay_ms=25)` |
| **Classic Outlook (Windows)** | `OUTLOOK.EXE` (Win32) | `dcc-cua` profile `outlook` → UIA `accessibility` (`Invoke` / `ValuePattern`) |
| **Outlook Web** | `outlook.live.com`, `outlook.office.com`, `outlook.office365.com` | `dcc-cua` profile `outlook` → `browser_dom` |

## Mandatory Execution Invariants

1. **Single persistent session (100% Swarm Companion continuity)**:
   - Open **one** `host-jsonl` / `task-jsonl` / `mcp-server` session on the exact
     `(pid, hwnd)` and keep it open across the entire multi-step workflow
     (`activate` → `reply` → `type_chars` → `verify_draft` → optional `send` →
     `verify_sent` → `stop_session`).
   - Never split a multi-step email reply into separate `open_session` /
     `stop_session` invocations — that causes the Swarm Companion overlay to
     flash and tear down between steps.
2. **Visible line-by-line typing**:
   - Use `type_chars` with `intent: "ordinary_edit"`,
     `delivery_mode: "foreground"`, and `delay_ms: 25` so text streams visibly
     line-by-line via `KEYEVENTF_UNICODE` (immune to Chinese/Japanese IME
     interference and interruptible at any moment via `Escape`).
   - Fall back to `clipboard_write` + context-menu Paste only for bodies over
     2,000 characters or when connected to an older host that does not support
     streaming `type_chars`.
3. **Draft-before-send safety boundary**:
   - Default to **draft-only** (omit `--send`).
   - Inspect a fresh screenshot of the drafted email (recipient, subject, body)
     before clicking **Send** (`发送` / `Send`).
   - Only send when explicitly authorized by the user, then verify the sent
     state (`You replied on` / `你已在 ... 答复`) with a fresh snapshot.

## Quick Usage

```bash
# Draft only: inspect the active desktop Outlook window and prepare a reply:
python scripts/outlook_cua_reply.py --pid 1234 --hwnd 5678 --body-file reply.txt

# Send flow: inspect the draft, then explicitly approve the prompt before the
# driver clicks Send and verifies the sent status. This is a separate invocation
# and always creates a new single session:
python scripts/outlook_cua_reply.py --pid 1234 --hwnd 5678 --body-file reply.txt --send
```

The `--send` command pauses after saving the draft so the operator can inspect
that exact draft and confirm it. It then sends within the same persistent
session; a second invocation must not recreate and immediately send the reply.
The driver currently targets desktop `olk.exe` and `OUTLOOK.EXE` windows. For
Outlook Web, use a DCC-CUA browser session that supplies the exact tab binding;
the desktop driver does not discover browser windows.
