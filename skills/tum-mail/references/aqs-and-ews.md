# AQS Search, EWS Internals & MCP Reference

## 1. Advanced Query Syntax (AQS)

Space-separated terms are ANDed by Exchange. Search covers one folder at a time (`--folder all` iterates across all mail folders except Outbox).

| Operator | Example | Notes |
|---|---|---|
| `from:` | `from:prof` | Matches display name or SMTP address |
| `to:` / `cc:` | `to:exam-office@tum.de` | Matches recipient display name or address |
| `subject:` | `subject:"master thesis"` | Quote multi-word phrases |
| `body:` | `body:deadline` | Full-text body search |
| `"..."` | `"permitted aids"` | Exact phrase across indexed fields |
| `hasattachments:` | `hasattachments:true` | `true` or `false` |
| `isread:` | `isread:false` | `true` or `false` |
| `isflagged:` | `isflagged:true` | `true` or `false` |
| `received:` | `received:>=2026-11-01` | Keep the colon before `>=` / `<` (day granularity) |

When `--query` is combined with `--unread`, `--flagged`, `--has-attachments`, `--since`, or `--before`, `tummail.py` automatically translates those flags into AQS terms because Exchange EWS rejects combining `<m:QueryString>` and `<m:Restriction>` in the same `FindItem` call.

## 2. Server-Side Deferred Sending (`PidTagDeferredSendTime`)

- **How it works:** `send --at` sets MAPI extended property `PidTagDeferredSendTime` (`0x3FEF`, PropertyTag `16367`, `SystemTime`) in UTC and invokes `SendItem`.
- **Server-side execution:** The message stays in `Drafts` (with `sendAt` populated in `list` / `scheduled`) until the Exchange transport delivers it — your computer may be powered off or offline.
- **Window:** Must be at least 1 minute in the future and at most 60 days ahead.
- **Verification:** After `SendItem`, `tummail.py` queries the item again. If the server dropped the deferred property and sent immediately, status reports `sent_immediately_schedule_not_kept`.
- **Canceling (`unschedule`):** Exchange EWS has no `AbortSubmit` operation. `unschedule` creates a brand-new unscheduled draft cloning Subject, HTML Body, Importance, `InReplyTo`, `References`, `To`/`Cc`/`Bcc`/`ReplyTo`, Categories, and all File/Item attachments, verifies recipient and attachment counts on the server, and only then issues `HardDelete` on the scheduled copy. Refuses within 60 seconds of the scheduled send time.

## 3. Meeting Invitations & `.eml` Export

- `get` automatically requests calendar properties (`calendar:Start`, `calendar:End`, `calendar:Location`, `calendar:Organizer`, `calendar:MyResponseType`) and attaches a `meeting` object whenever present on `IPM.Schedule.Meeting.*` items.
- `export --id <ref>` downloads full RFC 5322 `MimeContent` as `<subject>_<ref>.eml`.

## 4. MCP Tool Mapping (`tummail mcp`)

| MCP Tool | Equivalent CLI Action | Read-Only | Destructive |
|---|---|---|---|
| `tum_mail_status` | `doctor` / `whoami` | Yes | No |
| `tum_mail_triage` | `triage` | Yes | No |
| `tum_mail_list` | `list` | Yes | No |
| `tum_mail_get` | `get` / `thread` | Yes | No |
| `tum_mail_folders` | `folders` | Yes | No |
| `tum_mail_resolve` | `resolve` | Yes | No |
| `tum_mail_scheduled` | `scheduled` | Yes | No |
| `tum_mail_download` | `download` / `export` | No (writes files) | No |
| `tum_mail_compose` | `draft` / `reply` / `replyall` / `forward` | No | No |
| `tum_mail_update_draft` | `update` | No | No |
| `tum_mail_unschedule` | `unschedule` | No | No |
| `tum_mail_organize` | `mark` / `label` / `labels` / `move` / `trash` / `untrash` / `junk` | No | No |
| `tum_mail_manage_folder` | `folder-create` / `folder-rename` / `folder-delete` | No | Yes |
| `tum_mail_send` | `send [--dry-run] [--at ...]` | No | Yes |
| `tum_mail_purge` | `purge --force` | No | Yes |
