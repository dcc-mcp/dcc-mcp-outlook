# dcc-mcp-outlook

Outlook adapter for the DCC-MCP ecosystem — thin application layer over
[dcc-mcp-office](https://github.com/dcc-mcp/dcc-mcp-office).

**Status: planned — not started.** This repository is a placeholder created
as part of the Office Automation Platform repo split (see
`dcc-mcp-office/docs/adr/006-shared-office-core-split.md`). Work starts in
Phase 3, blocked on the `dcc-mcp-office` M1 (COM MVP) release.

## Install and enable with the DCC-MCP CLI

The official `dccmcp` CLI is the standard installation and enablement path for
DCC-MCP adapters and skills. `dcc-mcp-cli` remains a compatibility executable
for existing automation, not a second installation source. Install a released
CLI from its [dedicated repository](https://github.com/dcc-mcp/dcc-mcp-cli),
review the installer before running it, and verify the command:

```bash
curl -fL https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.sh -o install-cli.sh
cat install-cli.sh
sh ./install-cli.sh
dccmcp --version
```

```powershell
Invoke-WebRequest https://raw.githubusercontent.com/dcc-mcp/dcc-mcp-cli/main/scripts/install-cli.ps1 -OutFile .\install-cli.ps1
Get-Content -Raw .\install-cli.ps1
& .\install-cli.ps1
dccmcp --version
```

Windows and macOS users should follow the release-specific instructions in the
CLI repository. Check the installed CLI help before running commands in a new
version. A discovery flow looks like this:

```bash
dccmcp --help
dccmcp doctor
dccmcp list
dccmcp describe <returned-tool-slug>
dccmcp call <returned-tool-slug> --json '{}'
```

This repository does not yet ship an installable Outlook adapter or skill. Once
Phase 3 lands, use `dccmcp search` with the host type advertised by `dccmcp list`,
then follow the returned next step and tool slug instead of assuming a tool name
or host identifier. Do not install this placeholder as if it were a release.

## Scope (proposal §11.2)

- - `outlook.message.create_draft` — drafts only by default
- `outlook.calendar.prepare_event`
- Classic Outlook → COM provider; New Outlook → Graph/Office.js provider
  (proposal §7, §19.4: identities and permissions kept separate)

## DCC-CUA Desktop Route (Experimental)

To support locally signed-in **New Outlook (`olk.exe`)**, **Classic Outlook (`OUTLOOK.EXE`)**, and **Outlook Web** without requiring COM/VSTO or Microsoft Graph tenant admin consent, this repository now includes a declarative DCC-CUA profile package, agent skill, and single-session draft/reply driver:

- `profiles/outlook/` — installable DCC-CUA semantic profile (`dcc-cua profile validate profiles/outlook`)
- `skills/dcc-outlook-cua/SKILL.md` — agent workflow enforcing single persistent sessions (continuous Swarm Companion presence), line-by-line Unicode typing (`delay_ms=25`), and draft-before-send boundaries
- `scripts/outlook_cua_reply.py` — single-session `dcc-cua host-jsonl` driver (defaults to draft-only; requires explicit `--send` to send)

The proposal separates drafts from sending and requires confirmation for
sending mail and creating or sending meeting invitations. These are project
policy requirements, independent of any vendor security prompt.

## Upstream

- `dcc-mcp-office` — protocol, IR, C# runtime, Open XML worker, security
  policy, generic skills.
- `dcc-mcp-core` — gateway, jobs, artifacts, skills runtime, lifecycle.

## License

MIT
