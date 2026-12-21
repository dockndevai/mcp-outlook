# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project
adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.5.2] - 2026-11-30

### Maintenance
- **2026-12-21 weekly run:** `npm audit --omit=dev --audit-level=moderate` and `npm audit --audit-level=high`
  both report 0 vulnerabilities. `npm outdated` showed only in-range bumps, so bumped
  `@modelcontextprotocol/sdk` from 1.32.2 to 1.32.3 and `typescript` from 7.0.2 to 7.1.2 (both within their
  existing `^` ranges; lockfile-only change). No open Dependabot PRs (3 open feature PRs from `dockndevai`
  left untouched — not dependency bumps). GitHub Actions pins already current (`checkout@v7`,
  `setup-node@v7`, `codeql-action@v4`, `gitleaks-action@v3`, `action-gh-release@v3`) — no change needed.
- **2026-12-14 weekly run:** `npm audit --omit=dev --audit-level=moderate` and `npm audit --audit-level=high`
  both report 0 vulnerabilities; `npm outdated` showed only dev-dependency patch bumps in range, so bumped
  `@types/node` from 26.6.11 to 26.6.12 and `tsx` from 4.23.13 to 4.23.16 (both within their existing `^`
  ranges). No open Dependabot PRs. GitHub Actions pins already current (`checkout@v7`, `setup-node@v7`,
  `codeql-action@v4`, `gitleaks-action@v3`, `action-gh-release@v3`) — no change needed.
- Cleared the critical `cross-spawn` advisory (GHSA-ghv9-86vm-4v8m, GHSA-m6qr-m48x-3xhh, GHSA-w3gc-668g-rf8f)
  with a lockfile-only `npm audit fix` (`cross-spawn` 7.0.6 → 7.1.2, transitive via `vitest`). `npm audit
  --omit=dev --audit-level=moderate` and `npm audit --audit-level=high` both report 0 vulnerabilities.
  `npm outdated` reported nothing else within range to bump; no open Dependabot PRs.
- Cleared the moderate `hono` advisories (GHSA-4m76-xfj5-7975, GHSA-h7mg-cq63-vhpq, GHSA-3gg2-335m-rxc6,
  GHSA-46wx-v44x-9hh2, GHSA-4h7h-rv7c-7m2v) and the moderate `@hono/node-server` advisories
  (GHSA-qv5m-9pm6-hqp3, GHSA-jpvv-r467-5p4w) with a lockfile-only `npm audit fix`
  (`hono` 4.13.13 → 4.13.23, `@hono/node-server` 2.1.4 → 2.1.11, both transitive via the MCP SDK). This
  also absorbs dependabot PR #13 (`@hono/node-server` 2.1.4 → 2.1.11), which auto-closes once this bump
  reaches main.
- Bumped `@types/node` (dev dependency) from 26.6.6 to 26.6.11 and `vitest` from 5.1.1 to 5.1.2 (both
  patch, within their existing `^` ranges).
- `npm audit --omit=dev --audit-level=moderate` and `npm audit --audit-level=high` both report 0
  vulnerabilities.

## [0.5.1] - 2026-11-23

### Maintenance
- Bumped `vitest` (dev dependency) from 5.1.0 to 5.1.1 (patch, within the existing `^5.1.0` range).
- `npm audit --audit-level=high` reports 0 high/critical advisories; two pre-existing moderate advisories
  (`hono`, `@hono/node-server`) remain, nested under `@modelcontextprotocol/sdk` (already the latest version
  satisfying its range), and will clear once the SDK bumps its own dependency.

## [0.5.0] - 2026-11-11

### Security
- Strict mode (`*_REQUIRE_HUMAN_APPROVAL`) now refuses an action whose target's version cannot be read (it used to proceed unpinned), and the approval prompt no longer calls reversible changes (moves, config changes) irreversible.
- **Approval prompts are fully reviewable.** Arguments are shown in full up to 16 000 characters (previously cut at 1500, so a padded prefix could hide the tail of a long statement); a longer action is refused instead of approved blind (the mail/chat body tools are the exception: an over-long prose body is summarised, since recipients/destination are always shown separately). Secret redaction in prompts matches whole words (`bypass`/`tokenizer` are no longer shown as `[redacted]`).
- laya-guard now receives the secret-redacted arguments (`canonicalArgs`) instead of `JSON.stringify(args)`, so credentials in tool arguments no longer reach the guard prompt, the guard daemon, or its log.
- **Approval no longer fails open on timeout.** The human-approval prompt used the MCP SDK's default
  60 s request timeout, and a timeout fell through to "approved" (the `OUTLOOK_ALLOW_SEND` /
  `OUTLOOK_ALLOW_DELETE` gate had already passed). A prompt nobody answered therefore auto-approved a send
  or a delete. A timeout is now a refusal, and the wait defaults to 5 minutes.
- **`upload_drive_file`, `move_message` and `move_drive_item` now ask a human first.** They change an existing
  object but had no confirmation. `upload_drive_file` can silently overwrite a file: it now reads what is at the
  path, shows the path, whether it overwrites (and the existing size) or creates a new file, and the byte length,
  and pins the file's `eTag` (or its absence) across the prompt. The moves show the item and the source and
  destination, and pin the message `changeKey` / OneDrive `eTag`. Dry-run still returns before any lookup or
  prompt. `create_drive_folder` stays unprompted: it is additive (name conflicts are renamed, never replaced).

### Added
- **Approvals are bound to the exact action.** The prompt shows the tool, the full (secret-redacted)
  arguments and a fingerprint; every approval and refusal is written to the audit log as
  `"audit":"approval"` with the fingerprint, resource version and `approvedBy` (`human` / `flag-only`).
  The same per-call binding applies to laya-guard `confirm` prompts.
- **Approvals are bound to the target's version.** `delete_message`, `delete_drive_item`, `cancel_event`,
  `delete_event` and `update_event` read a version token before the prompt and again after the human
  answers, and refuse if it changed (Graph `changeKey` for messages and events, `eTag` for OneDrive items).
- `send_mail`, `reply_mail`, `forward_mail`, `create_event` and `respond_to_event` have no existing object to
  version; they are bound to the fingerprint of the exact arguments. `send_mail` lists to/cc/bcc, subject and
  body length in the prompt outside the (1500-character) arguments dump; `reply_mail`, `forward_mail`,
  `update_event`, `respond_to_event`, `cancel_event` and the delete tools show the original message / event /
  item they act on.
- `OUTLOOK_REQUIRE_HUMAN_APPROVAL=true` — refuse these operations when the client cannot elicit.

Tracking issue: https://github.com/dockndevai/mcp-core/issues/1

## [0.4.5] - 2026-11-09

### Changed
- Routine dependency maintenance: `npm audit --audit-level=high` reported 0 advisories (no high/critical vulnerabilities to fix this pass). Took in-range patch bump for `vitest` (5.0.5 → 5.1.0). No feature or behavior changes; `npm audit` reports 0 vulnerabilities before and after.

## [0.4.4] - 2026-11-02

### Changed
- Routine dependency maintenance: `npm audit --audit-level=high` reported 0 advisories (no high/critical vulnerabilities to fix this pass). Took the in-range patch bump for `@types/node` (26.6.5 → 26.6.6). No feature or behavior changes; `npm audit` reports 0 vulnerabilities before and after.

## [0.4.3] - 2026-10-26

### Changed
- Dependency/security maintenance: ran `npm audit fix` to clear a high-severity `body-parser` DoS advisory (GHSA-27r3-jxmh-p828, body-parser 2.3.0 → 2.4.0) and moderate `fast-uri` advisories (GHSA-w74x-v6f9-j3xg, GHSA-xhq7-xmqj-769h, GHSA-wjr9-j795-jxcr, GHSA-333x-w4r6-6crp, fast-uri 3.1.8 → 3.1.9), both transitive. Took in-range patch bump for `@modelcontextprotocol/sdk` (1.32.1 → 1.32.2). `npm audit` now reports 0 vulnerabilities. No feature or behavior changes; the Graph OAuth/PKCE auth module (`src/graph/auth.ts`) was not touched.

## [0.4.2] - 2026-10-19

### Changed
- Routine dependency maintenance: `npm audit --audit-level=high` reported 0 advisories (no high/critical vulnerabilities to fix this pass). Took in-range patch bumps for `vitest` (5.0.3 → 5.0.5) and `zod` (4.6.6 → 4.6.7). No feature or behavior changes.

## [0.4.1] - 2026-10-12

### Maintenance
- Routine dependency maintenance: updated `zod`, `@types/node`, `tsx` and `vitest` to their latest
  in-range versions. No behavior change; `npm audit` reports 0 vulnerabilities before and after.

## [0.4.0] - 2026-10-10

### Added
- **Calendar support (Microsoft Graph).** Nine tools across read/read-write/admin: `list_calendars`,
  `list_events` (a start/end window expands recurring events via calendarView), `get_event`,
  `get_free_busy` (availability for one or more people); `create_event`, `update_event`,
  `respond_to_event` (accept/decline/tentative); and `cancel_event`, `delete_event`.
- Calendar **writes are gated** the same way as mail: creating/updating/responding notify
  attendees/organizers, so they need `OUTLOOK_ALLOW_SEND=true` plus a human confirmation; cancelling
  and deleting need admin mode plus `OUTLOOK_ALLOW_DELETE=true`.
- Added the `Calendars.ReadWrite` delegated scope to the defaults. **Access is governed by the Microsoft
  account's granted scopes** — if the token isn't consented for calendar, Graph returns 403; the server's
  modes/flags are defence in depth on top. Override with `OUTLOOK_SCOPES` to downscope.

## [0.3.0] - 2026-09-29

### Added
- **Optional AI risk guard (laya-guard).** Mutating tools can consult a local [laya-guard](https://github.com/dockndevai/laya-guard) daemon that classifies each operation allow / confirm / block before it runs. Runs after the deterministic policy gates and can only *tighten*, never grant; fails closed. Off by default (`OUTLOOK_GUARD_MODE=monitor|enforce`).

## [0.2.0] - 2026-09-17

### Added
- **OneDrive file management** (Microsoft Graph Files API), 8 new tools: `list_drive_items`,
  `get_drive_item`, `search_drive_files`, `download_drive_file` (read); `upload_drive_file`,
  `create_drive_folder`, `move_drive_item` (read-write); and `delete_drive_item` (admin +
  `OUTLOOK_ALLOW_DELETE`, → recycle bin, with human confirmation). Items are addressed by a path
  relative to the drive root or by item id. The interactive login now also requests the
  `Files.ReadWrite` scope. 22 tools total.

### Added
- Initial release: a safe-by-default MCP server for Microsoft Outlook mail over Microsoft Graph.
  14 tools across read/read-write/admin: `whoami`, `list_folders`, `list_messages`,
  `search_messages`, `get_message`, `list_attachments`, `list_contacts`, `create_draft`,
  `send_mail`, `reply_mail`, `forward_mail`, `mark_read`, `move_message`, and `delete_message`.
- **Browser sign-in** (default): OAuth authorization-code + PKCE with a loopback redirect. The
  server opens the Microsoft sign-in page, caches the access/refresh token on disk (0600), and
  refreshes silently — it never handles your password. App-only (client-credentials) and static
  bearer-token auth are also supported and auto-detected.
- Security model: access modes (read-only/read-write/admin), a dedicated **send gate**
  (`OUTLOOK_ALLOW_SEND`) on top of read-write for send/reply/forward, folder allowlist and protected
  folders, delete opt-in (`OUTLOOK_ALLOW_DELETE`), dry-run, JSON audit logging, and attachment-byte
  redaction.
- **Human-in-the-loop confirmation** via MCP [elicitation](https://modelcontextprotocol.io/specification/draft/client/elicitation):
  sending mail and deleting a message pause and ask the human to approve the exact action; clients
  that can't elicit fall back to the `*_ALLOW_*` flag gates.
- MCP tool annotations derived from each tool's capability, with a test keeping them consistent.
