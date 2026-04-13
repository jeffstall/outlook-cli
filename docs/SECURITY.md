# Security Model

This document describes the security architecture of `outlook-cli`.

## Threat Model

`outlook-cli` is designed to be used by AI agent platforms (OpenClaw, NanoClaw) where the tool has access to real email and calendar data. The primary threats are:

1. **Unauthorized email sending** — An AI agent or compromised system could send emails without user knowledge
2. **Token theft** — Cached tokens could be exfiltrated and used by an attacker
3. **Scope escalation** — The tool could be modified to request more permissions than intended
4. **Data exfiltration** — Email/calendar data could be sent to unauthorized third parties

## Security Boundaries

### 1. No Mail.Send (Primary Boundary)

The Azure App Registration **must not include Mail.Send** permission. This is enforced at two levels:

**Level 1 — Azure Identity Platform:** The app registration physically cannot obtain a token with Mail.Send scope. Even if the code is compromised, the Microsoft identity platform will not issue a token with that permission.

**Level 2 — JWT Validation (Defense-in-Depth):** Every access token is decoded and checked for forbidden scopes before use. If `Mail.Send`, `Mail.Send.Shared`, or `Mail.ReadWrite.All` appears in the `scp` claim, the token is rejected and the operation fails.

```
Forbidden scopes: Mail.Send, Mail.Send.Shared, Mail.ReadWrite.All
```

### 2. Encrypted Token Storage

Refresh tokens are encrypted at rest using:

- **Algorithm:** AES-256-GCM (authenticated encryption)
- **Key derivation:** PBKDF2 with 310,000 iterations and SHA-512
- **Salt:** 32 random bytes per encryption (unique per save)
- **IV:** 16 random bytes per encryption
- **Authentication tag:** 16 bytes (prevents tampering)

The encryption passphrase can be:
- Set via `OUTLOOK_CLI_PASSPHRASE` environment variable (recommended for shared environments)
- Machine-derived from `username@hostname:account-alias` (convenient for personal machines)

### 3. Drafts Only (No Send Capability)

The `mail draft` command creates a draft in the Drafts folder. There is no `mail send` command because:
1. The permission doesn't exist in the app registration
2. The token validator would reject any token that somehow had Mail.Send
3. No code path exists to call the `/messages/{id}/send` endpoint

### 4. Write Confirmation

All write operations (draft creation, message move, calendar event creation) prompt for user confirmation before executing. This can be bypassed with `--yes` for scripted/agent use.

## Token Lifecycle

```
User authenticates (browser or device code)
        ↓
Microsoft issues access token (1hr) + refresh token (~90 days)
        ↓
Tokens encrypted with AES-256-GCM → stored in ~/.outlook-cli/cache-<alias>.enc
        ↓
On each CLI invocation:
  1. Decrypt cache
  2. MSAL acquireTokenSilent (uses refresh token if access token expired)
  3. Validate JWT scopes (reject Mail.Send)
  4. Make Graph API call
  5. Re-encrypt cache if changed
```

## File Permissions

On Unix systems, the `~/.outlook-cli/` directory should have restrictive permissions:

```bash
chmod 700 ~/.outlook-cli
chmod 600 ~/.outlook-cli/*.enc
chmod 600 ~/.outlook-cli/accounts.json
```

On Windows, the directory inherits user-level ACLs from the home directory.

## Allowed Scopes

| Scope | Purpose | Risk Level |
|---|---|---|
| `User.Read` | Identify the logged-in user | Low |
| `Mail.Read` | Read emails | Medium |
| `Mail.ReadWrite` | Read + create drafts + move/flag | Medium |
| `Calendars.Read` | Read calendar events | Low |
| `Calendars.ReadWrite` | Read + create/modify events | Medium |
| `offline_access` | Get refresh token for silent renewal | Low |

## What outlook-cli Cannot Do

- ❌ Send emails
- ❌ Delete emails permanently (only move to Deleted Items)
- ❌ Access other users' mailboxes (delegated scopes not requested)
- ❌ Access admin-level mail data (application permissions not requested)
- ❌ Modify mail rules or inbox settings
- ❌ Access files, SharePoint, Teams, or other M365 services

## Recommendations

1. **Review your Azure app permissions** periodically at [portal.azure.com](https://portal.azure.com)
2. **Set `OUTLOOK_CLI_PASSPHRASE`** in production/shared environments
3. **Restrict file permissions** on `~/.outlook-cli/`
4. **Use device code flow** on shared/untrusted machines to avoid caching credentials
5. **Rotate tokens** by running `outlook-cli auth logout && outlook-cli auth login` periodically
