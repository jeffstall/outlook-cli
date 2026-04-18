# Security Model

This document describes the security architecture of `outlook-cli`. For the comprehensive
enterprise security design document with STRIDE analysis, NIST/OWASP mappings, and code
citations, see [`SECURITY-DESIGN.md`](SECURITY-DESIGN.md).

## Threat Model

`outlook-cli` is designed to be used by developers, administrators, and AI agent platforms
(OpenClaw, NanoClaw) where the tool has access to real email, calendar, and contact data.
The primary threats are:

1. **Unauthorized email sending** — An AI agent or compromised system could send emails without user knowledge
2. **Token theft** — Cached tokens could be exfiltrated and used by an attacker
3. **Scope escalation** — The tool could be modified to request more permissions than intended
4. **Data exfiltration** — Email/calendar data could be sent to unauthorized third parties

## Security Boundaries

### 1. Forbidden Scope: Mail.ReadWrite.All

`Mail.ReadWrite.All` is an application-level permission that grants access to **every mailbox
in the organization** without user consent. This scope is permanently forbidden. It is enforced
at two levels:

**Level 1 — Azure Identity Platform:** The app registration should not include `Mail.ReadWrite.All`.
Even if it does, Level 2 catches it.

**Level 2 — Token Validation (Defense-in-Depth):** Every access token is validated before use.
The `validateTokenScopes()` function (`src/node/security/token-validator.js`, line 26) checks
both the MSAL result's scopes array and the decoded JWT `scp` claim. If `Mail.ReadWrite.All`
appears, the token is rejected and the operation fails with a `SECURITY` error.

```
Forbidden scope: Mail.ReadWrite.All
```

**Note:** `Mail.Send` and `Mail.Send.Shared` are **allowed** scopes. The `mail send` command
uses these to send drafts. Per-account restrictions can limit sending via the permissions
system in `accounts.json` (see [Configurable Permissions](#5-configurable-permissions)).

### 2. Encrypted Token Storage

Refresh tokens are encrypted at rest using:

- **Algorithm:** AES-256-GCM (authenticated encryption, NIST SP 800-38D)
- **Key derivation:** PBKDF2 with 310,000 iterations and SHA-512 (OWASP 2023 recommended minimum)
- **Salt:** 32 random bytes per encryption (unique per save)
- **IV:** 12 random bytes per encryption (96-bit, NIST recommended for GCM)
- **Authentication tag:** 16 bytes (full GCM tag — prevents tampering)

The encryption passphrase can be:
- Set via `OUTLOOK_CLI_PASSPHRASE` environment variable (recommended for production/shared environments)
- Machine-derived from `username@hostname:account-alias` (convenient for personal machines)

For full cryptographic details, see [SECURITY-DESIGN.md §5](SECURITY-DESIGN.md#5-token-storage--encryption).

### 3. Read-Only Account Mode

Accounts configured with `mode: "read-only"` in `accounts.json` are restricted to
read-only Graph API scopes at login time. Write operations are blocked at two levels:

1. **MSAL scope request** — read-only accounts request only `Mail.Read`, `Calendars.Read`,
   `Contacts.Read`, and their `.Shared` equivalents. Azure AD will not issue a token
   with write permissions.
2. **CLI write-guard** (`src/node/security/write-guard.js`) — before executing any write
   operation, the CLI checks `isReadOnly(accountAlias)` and exits with an error if true.

```bash
# Configure a read-only account
outlook-cli account add monitoring --client-id YOUR_ID --read-only
outlook-cli auth login --account monitoring
```

### 4. Write Confirmation

All write operations (draft creation, message move, calendar event creation, email sending)
prompt for user confirmation before executing. This can be bypassed with `--yes` for
scripted/agent use.

### 5. Configurable Permissions

Individual accounts can have custom permission configurations in `accounts.json`:

```json
{
  "accounts": {
    "agent-account": {
      "permissions": {
        "allowed": ["Mail.Read", "Mail.ReadWrite", "Mail.Send"],
        "forbidden": [],
        "send_to": ["approved@company.com", "team@company.com"]
      }
    }
  }
}
```

- **`allowed`/`forbidden`**: Control which Graph API scopes the account can use
- **`send_to`**: Whitelist of email addresses the account can send to (empty = unrestricted)
- **Inheritance**: `defaults` block → `parent` chain → account-specific overrides
- **`+`/`-` modifiers**: Additive/subtractive scope changes from parent

## Token Lifecycle

```
User authenticates (browser PKCE or device code flow)
        ↓
Azure AD issues access token (1hr) + refresh token (~90 days)
        ↓
Tokens encrypted with AES-256-GCM → stored in ~/.outlook-cli/cache-<alias>.enc
        ↓
On each CLI invocation:
  1. Decrypt cache (PBKDF2 key derivation + AES-GCM decrypt)
  2. MSAL acquireTokenSilent (uses refresh token if access token expired)
  3. validateTokenScopes() — reject Mail.ReadWrite.All
  4. Make Graph API call over HTTPS
  5. Re-encrypt cache if MSAL updated it (new access token, rotated refresh token)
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

### Default Scopes (full mode)

| Scope | Purpose | Risk Level |
|---|---|---|
| `User.Read` | Identify the logged-in user | Low |
| `Mail.Read` | Read own emails | Medium |
| `Mail.ReadWrite` | Create drafts, move, flag, mark-read | Medium |
| `Mail.Send` | Send email from own account | High |
| `Mail.Read.Shared` | Read delegate mailboxes (`--as` flag) | Medium |
| `Mail.ReadWrite.Shared` | Create drafts in delegate mailboxes | Medium |
| `Mail.Send.Shared` | Send on behalf of delegate | High |
| `Calendars.Read` | Read own calendar events | Low |
| `Calendars.ReadWrite` | Create and modify own events | Medium |
| `Calendars.Read.Shared` | Read delegate calendars | Low |
| `offline_access` | Get refresh token for silent renewal | Low |

### Read-Only Scopes

| Scope | Purpose |
|---|---|
| `User.Read` | Identity |
| `Mail.Read` | Read own mail |
| `Mail.Read.Shared` | Read delegate mail |
| `Calendars.Read` | Read own calendar |
| `Calendars.Read.Shared` | Read delegate calendars |
| `Contacts.Read` | Read contacts |
| `offline_access` | Token refresh |

### Optional Scopes (opt-in)

| Scope | Purpose | Risk Level | Required For |
|---|---|---|---|
| `Files.Read` | Read OneDrive files (list, download) | Medium | `drive list`, `drive download`, `drive search` |
| `Files.ReadWrite` | Upload files, create folders, sharing links | High | `drive upload`, `drive mkdir`, `drive share` |

> **Note:** Files/OneDrive scopes are not included in the default scope list. They must be added to the Azure App Registration first, then the user must re-authenticate. This prevents token acquisition failures for users who haven't configured OneDrive permissions.

## What outlook-cli Cannot Do

- ❌ Access all mailboxes in the organization (`Mail.ReadWrite.All` is forbidden)
- ❌ Delete emails permanently (only move to Deleted Items via `mail delete`)
- ❌ Access admin-level mail data (application permissions not requested — delegated only)
- ❌ Modify mail rules, inbox settings, or transport rules
- ❌ Access Teams, SharePoint, or Planner data (OneDrive files only, with opt-in)
- ❌ Bypass Azure AD conditional access policies or MFA requirements

## Recommendations

1. **Review your Azure app permissions** periodically at [portal.azure.com](https://portal.azure.com).
   Verify `Mail.ReadWrite.All` is not granted.
2. **Set `OUTLOOK_CLI_PASSPHRASE`** in production/shared environments via a secrets manager
   (Azure Key Vault, HashiCorp Vault, environment variable injection).
3. **Restrict file permissions** on `~/.outlook-cli/` (see [File Permissions](#file-permissions)).
4. **Use device code flow** on shared/untrusted machines: `outlook-cli auth login --device-code`
5. **Rotate tokens** by running `outlook-cli auth logout && outlook-cli auth login` quarterly.
6. **Use read-only mode** for monitoring accounts that should only observe, not modify.
7. **Configure `send_to` whitelists** for agent accounts to limit who they can email.
8. **Enable telemetry** (`OUTLOOK_CLI_TELEMETRY=1`) for production monitoring of Graph API
   latency, error rates, and throttling events.
9. **Run `outlook-cli doctor`** periodically to validate configuration health.

## COM Bridge Security

When using the COM Bridge provider (`provider: "bridge"` in accounts.json), the security model
differs from the Graph API path:

- **Authentication:** HMAC-SHA256 shared secret (not OAuth). Every request is signed with a
  timestamp and nonce. The bridge verifies the signature and rejects replays (60s window).
- **Access mode:** The bridge supports `read-only` mode, blocking all write operations at the
  HTTP middleware level regardless of what the CLI requests.
- **Send controls:** Even in read-write mode, the bridge enforces recipient whitelists/blocklists,
  maximum recipient counts, and optional subject requirements.
- **No tokens stored:** The bridge relies on Outlook Desktop's existing authentication — no
  OAuth tokens or credentials are stored by the bridge itself.
- **Transport:** The bridge uses HTTP (not HTTPS) by default. For production, use a reverse
  proxy with TLS or restrict network access to trusted hosts.

See [Security Design Document](SECURITY-DESIGN.md#95-com-bridge-security-model) for the full
bridge threat model and comparison with Graph API security.

## Further Reading

- [Security Design Document](SECURITY-DESIGN.md) — comprehensive enterprise security review
  with STRIDE analysis, NIST/OWASP mappings, attack scenarios, and code citations
- [Azure App Setup](AZURE-SETUP.md) — step-by-step app registration with permission guidance
- [Multi-Account Configuration](MULTI-ACCOUNT.md) — per-account permission scoping
- [Self-Hosting Guide](self-hosting.md) — production deployment recommendations
