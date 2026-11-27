# Setup & Troubleshooting

## 1. Username Format

TUM / MWN Exchange requires your **TUM-ID** (e.g., `ab12xyz` under domain `ADS`), **not** your alias email address (`firstname.lastname@tum.de`), for NTLMv2 authentication.
- `tummail.py` defaults `--domain` to `ADS` and strips an optional `ads\` prefix automatically if entered.
- Default endpoint: `https://mail.tum.de/EWS/Exchange.asmx` (you can switch to `https://xmail.mwn.de/EWS/Exchange.asmx` via `tummail config set ews ...`).

## 2. Credential Storage by OS

Run `auth setup` in your **own terminal** (never paste passwords into an AI chat):

```bash
python3 skills/tum-mail/scripts/tummail.py auth setup
# or if installed via uv / pipx:
tummail auth setup
```

| OS | Default Backend | Storage Mechanism |
|---|---|---|
| **Windows** | `credman` | Windows Credential Manager (`tum-mail:<ews>`) |
| **macOS** | `keychain` | macOS Keychain via `/usr/bin/security` (piped via stdin) |
| **Linux (Desktop)** | `secret-tool` | Freedesktop Secret Service (`libsecret` / GNOME Keyring / KWallet) |
| **Headless / WSL / CI** | `file` or `env` | `0600` JSON file in OS config dir, or `TUM_MAIL_USER` + `TUM_MAIL_PASSWORD` env vars |

## 3. Lockout Guard (`AUTH_FAILED` / `AUTH_BLOCKED`)

LRZ locks TUM-ID accounts after repeated failed login attempts. To protect your account:
1. Any HTTP `401` after an NTLMv2 Type 3 handshake writes a SHA-256 fingerprint of `(server, domain, user, password)` to `auth-blocked.json` and aborts with `AUTH_FAILED`.
2. Subsequent calls check this fingerprint **before opening a network connection** and abort locally with `AUTH_BLOCKED`.
3. `auth setup` refuses re-saving the exact same blocked password unless `--force` is passed. Saving a new password clears the block upon the first successful request.

## 4. Persistent Preferences (`config`)

```bash
tummail config get
tummail config set download_dir ~/Documents/tum-attachments
tummail config set signature "Best regards,\nYour Name"
tummail config set timezone "Europe/Berlin"
```

## 5. Error Code Reference

| Code | Meaning & Action |
|---|---|
| `NO_CREDENTIAL` | Run `tummail auth setup` in your terminal |
| `AUTH_FAILED` / `AUTH_BLOCKED` | Password rejected; update via `tummail auth setup` (do not retry blindly) |
| `SAME_BLOCKED_PASSWORD` | Entered the same password that already triggered a 401; use your updated password |
| `NETWORK` | Offline or EWS server unreachable; check internet/VPN and `tummail doctor` |
| `SEND_STATE_UNKNOWN` | Connection dropped mid-`SendItem`; check `list --folder sent` and `scheduled` first |
| `UNKNOWN_REF` / `EWS_ERROR_ErrorItemNotFound` | Ref stale or item moved/deleted; re-run `list` or `get` |
| `INVALID_RECIPIENT` | Name given instead of email address; run `resolve --name ...` first |
| `ATTACHMENTS_TOO_LARGE` | Attachments exceed 25 MB; share a cloud link or pass `--force` |

## 6. OpenAI Codex & Sandbox Notes

- **Plugin & Skill setup:** Install via `codex plugin marketplace add trouties/tum-mail` followed by `codex plugin add tum-mail@tum-mail-marketplace`, or install the skill with `npx skills add trouties/tum-mail`. Trigger explicitly with `$tum-mail` or ask in natural language.
- **Sandbox restrictions:** Under Codex `read-only` or network-restricted sandboxes, shell invocations of `tummail.py` may require approval to reach the OS keyring and `mail.tum.de`. To run mail tools outside the command sandbox, install the CLI (`uv tool install git+https://github.com/trouties/tum-mail`) and register the MCP server (`codex mcp add tum-mail -- tummail mcp`).
