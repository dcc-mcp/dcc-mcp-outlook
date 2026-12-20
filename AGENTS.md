# AGENTS.md — dcc-mcp-outlook

> **Placeholder repository — no implementation yet.**

Thin Outlook adapter over `dcc-mcp-office` (ADR-006 split). Planned for
Phase 3 and graded `host_limited`. It implements no capability yet; the
scope in [README.md](./README.md) is a plan, not an available feature.

The proposal (§7, §19.4) separates two routes with different capabilities
and authorization boundaries: the Classic Outlook desktop COM/MAPI route
(needs a locally installed Outlook; [Object Model Guard prompts](https://learn.microsoft.com/en-us/office/vba/outlook/how-to/security/security-behavior-of-the-outlook-object-model)
depend on calling context, antivirus status and administrator policy) and
the New Outlook / cloud Graph and Office.js route (the proposal treats it
as the headless option, with identities and permissions separate from COM).
[New Outlook on Windows does not support COM or VSTO add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/outlook-add-ins-overview).
A Graph application registration needs appropriate authorization:
[application permissions require admin consent](https://learn.microsoft.com/en-us/graph/permissions-overview),
while delegated consent depends on the permission and tenant policy. Neither
route is implemented here.

`host_limited` records a host limitation on the Classic Outlook COM route:
a real Outlook COM session and any required interactive prompts are not
exercised on a hosted CI runner, and this project has no established unattended
CI acceptance path. It is not a blanket CI exemption. This repository runs
`.github/workflows/docs-ci.yml` (markdown lint) and
`.github/workflows/repo-contract.yml` (repository contract) on every pull
request; those gates verify the documentation and static repository
contract and apply as usual. The grade describes the current placeholder,
not a permanent property. Here it is prose-level; `dcc-mcp-word` already
ships a machine-readable grading contract (`capabilities.py`,
`host_matrix.py`). See the platform proposal in
`dcc-mcp-office/docs/proposals/office-automation-platform-v1.0.md`.

The proposal separates drafts from sending and requires confirmation for
sending mail and creating or sending meeting invitations. These project
policy requirements are independent of vendor security prompts.

The `dcc-mcp-office` M1 (COM MVP) blocker is resolved — it shipped in
`dcc-mcp-office` v0.2.0.
