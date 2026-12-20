# dcc-mcp-outlook

Outlook adapter for the DCC-MCP ecosystem — thin application layer over
[dcc-mcp-office](https://github.com/dcc-mcp/dcc-mcp-office).

**Status: Phase 3 planned; an experimental DCC-CUA route is included, while
the formal Outlook adapter is not released.** This repository was created as
part of the Office Automation Platform repo split (see
`dcc-mcp-office/docs/adr/006-shared-office-core-split.md`).

Outlook stays in the plan, but it is graded `host_limited`. The proposal
(§7, §19.4) describes two routes with different capabilities and
authorization boundaries:

- **Classic Outlook** — desktop automation through the Outlook Object
  Model / MAPI/COM. It needs a locally installed Outlook. Object Model
  Guard prompts depend on the calling context, antivirus status and
  administrator policy; see [Microsoft's security behavior](https://learn.microsoft.com/en-us/office/vba/outlook/how-to/security/security-behavior-of-the-outlook-object-model).
- **New Outlook / cloud** — Microsoft Graph and Office.js / Outlook Web
  Add-ins. [New Outlook on Windows does not support COM or VSTO add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/outlook-add-ins-overview).
  The proposal treats the cloud route as a headless option, with identities
  and permissions separate from the COM provider. A Graph application
  registration needs appropriate authorization: application permissions
  require admin consent, while delegated consent depends on the
  permission and tenant policy ([Microsoft Graph permissions](https://learn.microsoft.com/en-us/graph/permissions-overview)).

The formal COM and Graph adapter routes remain unimplemented, so no released
adapter capability is claimed as available.

The `host_limited` grade records a host limitation on the Classic Outlook
COM route: a real Outlook COM session and any required interactive prompts
are not exercised on a hosted CI runner, so this project has no established
unattended CI acceptance path. It is not a blanket CI exemption. This repository
does run CI — `.github/workflows/docs-ci.yml` (markdown lint) and
`.github/workflows/repo-contract.yml` (repository contract) check the
documentation and static repository contract on every pull request, and
those gates apply here as usual. The grade describes the current
placeholder, not a permanent property or a promise about future host
capabilities; once a headless, CI-verifiable path exists, it should be
verified in CI.

Moving off the `host_limited` grade — that is, reaching a path CI can
verify automatically — requires, at minimum:

1. a Microsoft Graph path for mail and calendar that CI can mock;
2. an Outlook document IR and COM backend in `dcc-mcp-office`, which today
   models only presentations, Word documents and workbooks;
3. evidence of real user demand for mail and calendar automation.

In this placeholder the grade is prose-level: it is not yet wired to the
machine-readable grading contract that `dcc-mcp-word` already ships in
`capabilities.py` and `host_matrix.py` (`verified` / `host_limited` /
`unimplemented`, with a host matrix and tests). A machine-readable
contract does exist in the ecosystem; this repository simply has not
adopted it yet.

The proposal scope below remains the intended scope, subject to the
`host_limited` constraints above.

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

This repository does not yet ship a released Outlook adapter. Once Phase 3
lands, use `dccmcp search` with the host type advertised by `dccmcp list`, then
follow the returned next step and tool slug instead of assuming a tool name or
host identifier. The experimental CUA route below is for local, explicitly
bound sessions and is not a replacement for the planned adapter release.

## Scope (proposal §11.2)

- `outlook.message.create_draft` — drafts only by default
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
