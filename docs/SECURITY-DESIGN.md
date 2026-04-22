# Security Design Document — outlook-cli

> **Version**: 2.0 | **Date**: April 2026 | **Classification**: Internal — For Security Review
>
> **Target Audience**: Windows OS engineers, Outlook/Exchange system engineers, enterprise
> security reviewers evaluating outlook-cli for production deployment.

---

## Table of Contents

1. [Executive Summary](#1-executive-summary)
2. [System Overview](#2-system-overview)
3. [Threat Model](#3-threat-model)
4. [Authentication Architecture](#4-authentication-architecture)
5. [Token Storage & Encryption](#5-token-storage--encryption)
6. [Authorization & Scope Management](#6-authorization--scope-management)
7. [Network Security](#7-network-security)
8. [Data at Rest](#8-data-at-rest)
9. [Agent Gateway Security](#9-agent-gateway-security)
10. [Supply Chain & Dependencies](#10-supply-chain--dependencies)
11. [Compliance & Standards Mapping](#11-compliance--standards-mapping)
12. [Known Limitations & Residual Risk](#12-known-limitations--residual-risk)
13. [Recommendations for Enterprise Deployment](#13-recommendations-for-enterprise-deployment)

---

## 1. Executive Summary

outlook-cli is a cross-platform command-line interface for Microsoft Outlook email,
calendar, and contacts via the Microsoft Graph API. It has two implementations — a
Node.js reference implementation (`src/node/`) and a C# NativeAOT-compiled binary
(`src/dotnet/`) — that share the same security model, file formats, and encrypted
token cache.

**Deployment contexts:**
- Standalone CLI tool on a developer or administrator workstation
- Gateway process inside OpenClaw/NanoClaw AI agent environments
- Automated CI/CD pipeline for email-driven workflows
- **COM Bridge proxy** — CLI communicates with Outlook Desktop via HMAC-authenticated HTTP bridge (enterprise environments where Graph API is unavailable)

**Security posture: defense-in-depth** with four enforcement layers:
1. **Azure App Registration** — defines the maximum possible permissions (Graph API provider)
2. **MSAL token acquisition** — requests only the scopes configured per account (Graph API provider)
3. **JWT scope validation** — inspects every token before use, rejects forbidden scopes (Graph API provider)
4. **CLI write-guard** — blocks write operations for read-only accounts at the command level
5. **Bridge HMAC authentication** — validates every request with HMAC-SHA256 + timestamp + nonce (COM Bridge provider)
6. **Bridge send controls** — recipient whitelists/blocklists, max recipients, require-subject enforcement (COM Bridge provider)

**Key cryptographic properties:**
- Token cache encrypted with AES-256-GCM (NIST SP 800-38D)
- Key derived via PBKDF2-HMAC-SHA512 with 310,000 iterations (OWASP 2023 minimum)
- Fresh random salt (32 bytes) and IV (12 bytes) per encryption operation
- Authentication tag (16 bytes) provides tamper detection

**Dependencies**: 3 Node.js production dependencies (all from Microsoft or well-established
maintainers), 6 NuGet packages (all Microsoft-published). No custom cryptographic
implementations — all crypto uses platform built-ins (`node:crypto`, `System.Security.Cryptography`).

---

## 2. System Overview

### 2.1 Architecture

```
User / Agent
    │
    ▼
┌─────────────────────────────────────────────────────────────┐
│ CLI Layer (Commander.js / System.CommandLine)               │
│  • Parse flags, validate input, resolve short IDs           │
│  • Write-guard: block writes for read-only accounts         │
│  • Confirmation prompts (--yes bypasses for agents)         │
└────────────────┬────────────────────────────────────────────┘
                 │
                 ▼
┌─────────────────────────────────────────────────────────────┐
│ Graph Client (src/node/graph/client.js, lines 21-370)       │
│  • Token acquisition via MSAL (silent → interactive)        │
│  • Token scope validation on every acquisition (line 151)   │
│  • HTTPS-only requests to graph.microsoft.com               │
│  • Retry logic: 401 → refresh token; 429 → Retry-After     │
│  • Timeout: 30s default with AbortController                │
└────────────────┬────────────────────────────────────────────┘
                 │ HTTPS (TLS 1.2+)
                 ▼
┌─────────────────────────────────────────────────────────────┐
│ Microsoft Graph API (v1.0)                                  │
│  • Server-side scope enforcement (403 on insufficient perms)│
│  • Rate limiting (429 with Retry-After header)              │
│  • Delegated permissions model (user context, not app)      │
└─────────────────────────────────────────────────────────────┘
```

### 2.2 Data Flow

```
Authentication:
  User → Browser/Device Code → Azure AD → Authorization Code → MSAL → Token
  Token → AES-256-GCM encrypt → ~/.outlook-cli/cache-<alias>.enc

API Request:
  CLI command → GraphClient.getToken() → decrypt cache → MSAL acquireTokenSilent
  → validateTokenScopes(result) → fetch(HTTPS) with Bearer token → response
```

### 2.3 Trust Boundaries

| Boundary | Inside (Trusted) | Outside (Untrusted) |
|---|---|---|
| **Local machine** | CLI process, encrypted cache, config files | Network, Graph API responses |
| **MSAL library** | Token lifecycle, PKCE, refresh rotation | Azure AD endpoints |
| **Azure AD** | Scope enforcement, token issuance | App Registration config (admin-controlled) |
| **Graph API** | Permission enforcement, data access | Third-party mailbox data |

---

## 3. Threat Model

### 3.1 Threat Actors

| Actor | Capability | Motivation |
|---|---|---|
| **Compromised AI agent** | Runs CLI commands with `--yes --json` | Send unauthorized email, exfiltrate data |
| **Local attacker** | Access to `~/.outlook-cli/` directory | Steal tokens, impersonate user |
| **Network attacker** | Man-in-the-middle position | Intercept tokens in transit |
| **Supply chain attacker** | Compromised npm/NuGet package | Inject malicious code into build |
| **Misconfigured admin** | Grants excessive Azure permissions | Accidentally enable `Mail.ReadWrite.All` |

### 3.2 STRIDE Analysis

| Threat | Category | Component | Mitigation | Residual Risk |
|---|---|---|---|---|
| Attacker obtains refresh token from disk | **Spoofing** | Token cache | AES-256-GCM encryption with PBKDF2 key derivation (`src/node/security/crypto.js`, line 18-24) | Low — requires local access + passphrase knowledge |
| Attacker modifies encrypted cache to inject scopes | **Tampering** | Token cache | GCM authentication tag detects any modification (16-byte tag, `crypto.js` line 21) | None — tampered files fail decryption |
| CLI operations not logged | **Repudiation** | Audit trail | SQLite operation logger records every command with correlation ID (`src/node/db/logger.js`) | Low — local DB can be deleted |
| Email data exposed to LLM pipeline | **Information Disclosure** | Agent gateway | PII redaction module (planned); read-only accounts limit data access | Medium — requires redaction deployment |
| Thousands of Graph API calls exhaust quota | **Denial of Service** | Graph client | Pagination limits (`maxPages` default 10), 429 retry with backoff (`client.js`, line 267-280) | Low — Graph API enforces per-user limits |
| Agent requests `Mail.ReadWrite.All` scope | **Elevation of Privilege** | Token validator | Forbidden scope enforcement on every token (`token-validator.js`, line 26) | None — blocked at both Azure AD and client |

### 3.3 Attack Scenarios

**Scenario 1: AI Agent Attempts Unauthorized Send**
```
Agent calls: outlook-cli mail send 1 --yes
  → CLI checks write-guard (read-only account? → blocked)
  → GraphClient.getToken() validates scopes (Mail.ReadWrite.All? → blocked)
  → Graph API enforces delegated permissions (no Mail.Send in token? → 403)
```
Three independent layers must all be bypassed. Even if the CLI is modified, the
Graph API enforces permissions server-side.

**Scenario 2: Stolen Cache File**
```
Attacker copies ~/.outlook-cli/cache-work.enc to another machine
  → Decryption requires passphrase
  → Default passphrase is username@hostname:alias (machine-bound)
  → Different machine = different hostname = wrong passphrase
  → PBKDF2(310k iterations) prevents brute-force (~100ms/attempt)
  → Even with OUTLOOK_CLI_PASSPHRASE, attacker needs the env var value
```

**Scenario 3: Compromised App Registration**
```
Admin accidentally adds Mail.ReadWrite.All to the app registration
  → User authenticates, Azure AD issues token with the scope
  → validateTokenScopes() (client.js line 151) decodes JWT
  → Finds "Mail.ReadWrite.All" in scp claim
  → Throws SECURITY error, refuses to proceed
  → Defense-in-depth catches what Azure AD allowed
```

---

## 4. Authentication Architecture

### 4.1 OAuth 2.0 Authorization Code with PKCE

outlook-cli uses the **Authorization Code flow with Proof Key for Code Exchange**
(RFC 7636) as the primary authentication method. This is the recommended flow for
native/CLI applications per RFC 8252 (OAuth 2.0 for Native Apps).

**Implementation** (`src/node/auth/auth-flows.js`, lines 43-126):

```
1. Generate PKCE codes (line 52):
   const { verifier, challenge } = await cryptoProvider.generatePkceCodes();
   // verifier: 43-128 char random string
   // challenge: SHA-256 hash of verifier, base64url-encoded

2. Build authorization URL (line 63):
   MSAL constructs URL with client_id, scopes, challenge, response_type=code

3. Start localhost HTTP server (line 69):
   Server listens on port 53847 for the callback

4. Open browser → user authenticates at login.microsoftonline.com

5. Azure AD redirects to http://localhost:53847/callback?code=AUTH_CODE

6. Exchange code for tokens (line 87):
   msalClient.acquireTokenByCode({ code, codeVerifier: verifier })
   // MSAL sends verifier to Azure AD, which verifies SHA-256(verifier) == challenge
```

**Why PKCE and not client secrets**: outlook-cli is a `PublicClientApplication`
(`src/node/auth/msal-client.js`, line 85). CLI tools cannot securely store client
secrets — any embedded secret would be extractable from the binary. PKCE provides
equivalent security without requiring a secret, by cryptographically binding the
token exchange to the original authorization request.

**MSAL library**: `@azure/msal-node` v5.1.2 (Node.js), `Microsoft.Identity.Client`
v4.67.x (C#). Both are official Microsoft libraries maintained by the Microsoft
Identity team. MSAL handles PKCE code generation, token refresh rotation, and
cache serialization internally.

### 4.2 Device Code Flow

For headless environments (containers, SSH sessions, CI runners), outlook-cli supports
the Device Code flow (RFC 8628). The user authenticates on a separate device with
a browser.

**Implementation** (`src/node/auth/auth-flows.js`, device code section):
```
1. Request device code from Azure AD
2. Display code + verification URL to user
3. Poll Azure AD until user completes authentication
4. Receive tokens on success
```

This flow is recommended for OpenClaw/NanoClaw containers that lack a browser.

### 4.3 Token Lifecycle

```
                    ┌─────────────────┐
                    │  User Login     │
                    │  (PKCE/Device)  │
                    └────────┬────────┘
                             │
                    ┌────────▼────────┐
                    │  Azure AD       │
                    │  Issues tokens: │
                    │  • Access (1hr) │
                    │  • Refresh(90d) │
                    └────────┬────────┘
                             │
              ┌──────────────▼───────────────┐
              │  MSAL Token Cache            │
              │  (in-memory + encrypted disk)│
              └──────────────┬───────────────┘
                             │
               ┌─────────────▼──────────────┐
               │  Each CLI invocation:      │
               │  1. Decrypt cache from disk│
               │  2. acquireTokenSilent()   │
               │     → access token valid?  │
               │       Yes → use it         │
               │       No  → use refresh tok│
               │  3. validateTokenScopes()  │
               │  4. Make Graph API call    │
               │  5. Re-encrypt if changed  │
               └────────────────────────────┘
```

**Token expiration handling**:
- Access token: ~1 hour. MSAL refreshes automatically via refresh token.
- Refresh token: ~90 days (Microsoft default). After expiry, user must re-authenticate.
- `acquireTokenSilent()` failure classification (`src/node/auth/msal-client.js`, lines 155-204):
  - `InteractionRequiredAuthError` → user must re-login (MFA change, password change)
  - `invalid_grant` → refresh token expired or revoked
  - `AADSTS50076/50079` → MFA required (conditional access policy change)
  - `AADSTS50173` → password changed since last login
  - Network errors → rethrown (not a token issue)

### 4.4 Multi-Tenant Support

The MSAL authority URL controls which Microsoft accounts can authenticate:

```javascript
// src/node/auth/msal-client.js, line 79
authority: `https://login.microsoftonline.com/${tenantId}`,
```

| `tenantId` Value | Account Types Accepted |
|---|---|
| `common` (default) | Personal Microsoft + work/school |
| `consumers` | Personal Microsoft accounts only |
| `organizations` | Work/school accounts only |
| Specific GUID | Single Azure AD tenant only |

The tenant is configured per account in `accounts.json`, allowing mixed environments
(e.g., personal email + corporate email with different tenants).

---

## 5. Token Storage & Encryption

### 5.1 Encryption Algorithm

**Algorithm**: AES-256-GCM (Galois/Counter Mode)
**Standard**: NIST SP 800-38D — Recommendation for Block Cipher Modes of Operation: Galois/Counter Mode

AES-GCM provides both **confidentiality** (encryption) and **integrity** (authentication).
The 16-byte authentication tag ensures that any modification to the ciphertext — even
a single bit flip — causes decryption to fail rather than produce corrupted plaintext.

**Implementation** (`src/node/security/crypto.js`, lines 18-24):
```javascript
const ALGORITHM = 'aes-256-gcm';
const IV_LENGTH = 12;       // 96-bit IV — NIST SP 800-38D §5.2.1.1 recommended
const SALT_LENGTH = 32;     // 256-bit salt for PBKDF2
const TAG_LENGTH = 16;      // 128-bit GCM authentication tag (full tag)
const KEY_LENGTH = 32;      // 256-bit key for AES-256
const PBKDF2_ITERATIONS = 310_000; // OWASP 2023 recommended minimum for PBKDF2-SHA512
const PBKDF2_DIGEST = 'sha512';
```

**C# equivalent** (`src/dotnet/Security/CryptoService.cs`, lines 23-40):
Uses `System.Security.Cryptography.AesGcm` with identical parameters. Both
implementations produce interoperable ciphertext — a cache encrypted by Node.js
decrypts correctly in C# and vice versa.

**Why 12-byte IV (not 16)**: NIST SP 800-38D §5.2.1.1 specifies that 96-bit (12-byte)
IVs are the recommended length for GCM. Other lengths require an additional hashing
step and provide no security benefit. The .NET `AesGcm` class requires exactly 12 bytes,
making this choice essential for cross-implementation interoperability.

### 5.2 Key Derivation

**Algorithm**: PBKDF2-HMAC-SHA512
**Standard**: NIST SP 800-132 — Recommendation for Password-Based Key Derivation

```javascript
// src/node/security/crypto.js, line 31-33
function deriveKey(passphrase, salt) {
  return pbkdf2Sync(passphrase, salt, PBKDF2_ITERATIONS, KEY_LENGTH, PBKDF2_DIGEST);
}
```

**310,000 iterations**: This matches the OWASP 2023 Password Storage Cheat Sheet
recommendation for PBKDF2-HMAC-SHA512. At typical hardware speeds, this produces
~100ms per key derivation attempt, making brute-force attacks impractical.

**Fresh salt per encryption**: Each call to `encrypt()` generates 32 random bytes
(`crypto.js`, line 40). This means identical plaintext encrypted at different times
produces completely different ciphertext, preventing precomputation attacks.

### 5.3 Binary Cache Format

```
Offset  Length  Field         Purpose
──────  ──────  ────────────  ──────────────────────────────────
0       32      salt          PBKDF2 salt (unique per encryption)
32      12      iv            GCM initialization vector (unique per encryption)
44      16      authTag       GCM authentication tag (integrity check)
60      var     ciphertext    MSAL serialized token cache (encrypted)
```

The format is intentionally simple — a single binary blob with no headers or metadata.
This avoids format-parsing vulnerabilities and makes implementation straightforward
in both languages.

### 5.4 Passphrase Sources

**Priority 1 — Environment variable** (recommended for production):
```bash
export OUTLOOK_CLI_PASSPHRASE="your-strong-passphrase-here"
```

**Priority 2 — Machine-derived** (convenient for personal machines):
```javascript
// src/node/security/crypto.js, lines 135-146
export function getPassphrase(accountAlias = 'default') {
  if (process.env.OUTLOOK_CLI_PASSPHRASE) {
    return process.env.OUTLOOK_CLI_PASSPHRASE;
  }
  const host = hostname();
  const user = userInfo().username;
  return `outlook-cli:${user}@${host}:${accountAlias}`;
}
```

**Machine-derived passphrase security analysis**:
- The passphrase format `outlook-cli:<user>@<host>:<alias>` is deterministic and
  predictable if the attacker knows the username, hostname, and account alias.
- However, the combination of PBKDF2(310k iterations) + AES-256-GCM means that
  even a known passphrase requires ~100ms per decryption attempt, and the attacker
  must first obtain the encrypted cache file (requiring local access).
- **Risk**: Low. An attacker with local filesystem access likely has simpler attack
  vectors (keylogger, process memory dump). The machine-derived passphrase provides
  adequate protection against casual theft (e.g., backup drives, shared filesystems).
- **Mitigation**: Production and shared environments should always set
  `OUTLOOK_CLI_PASSPHRASE` to a strong, randomly-generated value stored in a
  secrets manager (Azure Key Vault, HashiCorp Vault, etc.).

**C# interoperability** (`src/dotnet/Security/CryptoService.cs`, line 143):
```csharp
var host = System.Net.Dns.GetHostName();  // Preserves original casing
```
Note: C# uses `Dns.GetHostName()` (not `Environment.MachineName`) because
`Environment.MachineName` uppercases the hostname on Windows, which would produce
a different passphrase than Node.js's `os.hostname()` and break interoperability.

### 5.5 Degradation Behavior

If decryption fails (wrong passphrase, corrupted file, format mismatch):
1. Log a warning to stderr: "Could not decrypt token cache. Starting fresh."
2. Initialize MSAL with an empty cache
3. User must re-authenticate (`outlook-cli auth login`)
4. **No crash, no stack trace, no data loss** — the encrypted file is preserved

This design prevents a corrupted cache from permanently locking out a user.

---

## 6. Authorization & Scope Management

### 6.1 Default Scopes

outlook-cli requests the following Microsoft Graph delegated permissions at login time.
Scopes are fixed per authentication session — changing them requires `auth logout`
followed by `auth login`.

**Default scopes** (`src/node/auth/msal-client.js`, lines 33-45):

| Scope | Purpose | Risk | Graph Endpoints Unlocked |
|---|---|---|---|
| `User.Read` | Display logged-in user info | Low | `GET /me` |
| `Mail.Read` | Read own mailbox | Medium | `GET /me/messages`, `GET /me/mailFolders` |
| `Mail.ReadWrite` | Create drafts, move, flag | Medium | `POST /me/messages`, `PATCH /me/messages/{id}` |
| `Mail.Send` | Send email from own account | High | `POST /me/messages/{id}/send`, `POST /me/sendMail` |
| `Mail.Read.Shared` | Read delegate mailboxes | Medium | `GET /users/{id}/messages` (with `--as` flag) |
| `Mail.ReadWrite.Shared` | Create drafts in delegate mailboxes | Medium | `POST /users/{id}/messages` |
| `Mail.Send.Shared` | Send on behalf of delegate | High | `POST /users/{id}/messages/{id}/send` |
| `Calendars.Read` | Read own calendar | Low | `GET /me/calendarView`, `GET /me/events` |
| `Calendars.ReadWrite` | Create/modify own events | Medium | `POST /me/events`, `PATCH /me/events/{id}` |
| `Calendars.Read.Shared` | Read delegate calendars | Low | `GET /users/{id}/calendarView` |
| `offline_access` | Refresh token for silent renewal | Low | (MSAL infrastructure — no API endpoint) |

### 6.2 Read-Only Account Mode

Accounts configured with `mode: "read-only"` use a reduced scope set that excludes
all write and send permissions.

**Read-only scopes** (`src/node/auth/msal-client.js`, lines 93-101):

| Scope | Purpose |
|---|---|
| `User.Read` | Identity |
| `Mail.Read` | Read own mail |
| `Mail.Read.Shared` | Read delegate mail |
| `Calendars.Read` | Read own calendar |
| `Calendars.Read.Shared` | Read delegate calendars |
| `Contacts.Read` | Read contacts |
| `offline_access` | Token refresh |

**Enforcement layers for read-only accounts**:

1. **MSAL scope request** (`msal-client.js`, line 115): Read-only accounts request
   only read scopes. Azure AD will not issue a token with write permissions because
   they were never requested.

2. **CLI write-guard** (`src/node/security/write-guard.js`, lines 26-33): Before
   executing any write operation (draft, move, flag, send, calendar create), the
   CLI checks `isReadOnly(accountAlias)`. If true, it prints an error and exits
   with non-zero status — the Graph API call is never made.

3. **Graph API server-side** (Microsoft infrastructure): Even if layers 1 and 2
   are bypassed, the Graph API will return HTTP 403 because the token lacks the
   required write permissions.

### 6.3 Forbidden Scope: Mail.ReadWrite.All

`Mail.ReadWrite.All` is an **application-level** permission that grants access to
**every mailbox in the organization** without user consent. This scope is permanently
forbidden in outlook-cli.

**Enforcement** (`src/node/security/token-validator.js`, line 26):
```javascript
const DEFAULT_FORBIDDEN_SCOPES = ['Mail.ReadWrite.All'];
```

**C# equivalent** (`src/dotnet/Security/TokenValidator.cs`, line 49):
```csharp
private static readonly HashSet<string> ForbiddenScopes = new(StringComparer.OrdinalIgnoreCase)
{
    "Mail.ReadWrite.All"
};
```

**Validation runs on every token acquisition** (`src/node/graph/client.js`, line 151):
```javascript
validateTokenScopes(result);
```

The validation performs two independent checks:
1. **MSAL result scopes array** — inspects `result.scopes` for forbidden entries
2. **JWT payload decode** — decodes the `scp` claim from the JWT payload and checks
   for forbidden entries (belt-and-suspenders approach)

For personal Microsoft accounts that return opaque (non-JWT) tokens, only check #1
applies. This is acceptable because the MSAL scopes array accurately reflects the
granted permissions regardless of token format.

### 6.4 Configurable Permissions

Beyond the global scope lists, individual accounts can have custom permission
configurations in `accounts.json`:

```json
{
  "accounts": {
    "restricted-agent": {
      "permissions": {
        "allowed": ["Mail.Read", "Calendars.Read"],
        "forbidden": ["Mail.Send"],
        "send_to": ["approved-recipient@company.com"]
      }
    }
  }
}
```

**Permission resolution** (`src/node/security/permissions.js`, line 145):
- `defaults` block → `parent` account inheritance → account-specific overrides
- `+`/`-` modifiers for additive/subtractive scope changes
- Circular reference detection prevents infinite loops (`resolveRecursive` with
  `visited` Set, lines 87-99)
- `send_to` whitelist restricts which email addresses the account can send to
  (`validateRecipients`, lines 159-171)

---

## 7. Network Security

### 7.1 Transport Layer

All Microsoft Graph API communication uses HTTPS exclusively.

```javascript
// src/node/graph/client.js, line 21
const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
```

The CLI does not support custom Graph API endpoints, HTTP proxies with TLS
termination, or any mechanism to downgrade to plain HTTP. The `node:https`
module (or .NET `HttpClient`) handles TLS negotiation using the platform's
default certificate store, which trusts the Microsoft certificate chain.

**TLS version**: Determined by the Node.js/CLR runtime. Node.js 20+ defaults to
TLS 1.2+ with modern cipher suites. .NET 8 uses `SslProtocols.None` (OS default),
which on modern Windows/Linux is TLS 1.2 or 1.3.

### 7.2 Request Authentication

Every Graph API request includes a Bearer token in the `Authorization` header
(RFC 6750):

```javascript
// src/node/graph/client.js, lines 210-211
const headers = {
  Authorization: `Bearer ${token}`,
  'Content-Type': 'application/json',
};
```

The token is never logged, written to disk in plaintext, or included in error
messages. Telemetry events record the endpoint and status code but not the token.

### 7.3 Timeout Protection

```javascript
// src/node/graph/client.js, lines 222-224
const controller = new AbortController();
const timer = setTimeout(() => controller.abort(), timeoutMs);
fetchOptions.signal = controller.signal;
```

Default timeout: 30 seconds (`client.js`, line 203). This prevents the CLI from
hanging indefinitely on network issues. Aborted requests emit a `graph.error`
telemetry event with `metadata: { error: 'timeout' }`.

### 7.4 Retry Logic

| Status Code | Behavior | Implementation |
|---|---|---|
| **401 Unauthorized** | Clear cached token, retry with fresh token | `client.js`, lines 259-263 |
| **429 Too Many Requests** | Wait `Retry-After` seconds (default 5), retry | `client.js`, lines 267-280 |
| **Other errors** | Throw with status code and response body | `client.js`, lines 302-320 |

**Maximum retries**: 2 (configurable via `options.maxRetries`). This prevents
infinite retry loops while handling transient failures gracefully.

**429 handling detail**: The CLI respects the `Retry-After` header from Microsoft
Graph, which indicates server-side throttle duration. The wait is logged to stderr
so the user sees "Rate limited. Waiting 5s..." and a telemetry event is emitted
with the `graph.throttle` type for monitoring.

### 7.5 Delegate Access Path Safety

When accessing another user's mailbox via `--as <email>`, the email is encoded
to prevent path injection:

```javascript
// src/node/graph/client.js, lines 70-73
get userPath() {
  if (this.delegateFor) {
    return `/users/${encodeURIComponent(this.delegateFor)}`;
  }
  return '/me';
}
```

`encodeURIComponent()` prevents path traversal attacks — an email like
`user@company.com/../../admin` would be encoded to
`user%40company.com%2F..%2F..%2Fadmin`, which the Graph API would reject as
an invalid user identifier.

---

## 8. Data at Rest

### 8.1 Configuration Directory

All outlook-cli data is stored in `~/.outlook-cli/` on the user's home directory.

| File | Encrypted | Sensitive | Content Description |
|---|---|---|---|
| `accounts.json` | No | Low | Account aliases, client IDs, tenant IDs, email addresses, mode (read-only/full). Client IDs are public (they identify the app registration, not a secret). |
| `cache-<alias>.enc` | **Yes** (AES-256-GCM) | **High** | MSAL serialized token cache containing access tokens (1hr expiry) and refresh tokens (~90 day expiry). One file per account. |
| `aliases.json` | No | Low | Contact name-to-email mappings for convenience addressing. |
| `config.json` | No | Low | Global CLI configuration (format preferences, telemetry opt-in). No secrets. |
| `outlook-cli.db` | No | Low | SQLite database (WAL mode) with operation logs and telemetry. Contains command names, timestamps, Graph API endpoints, and durations. Does not contain email content, tokens, or credentials. |
| `page-state.json` | No | None | Pagination cursor for `--page next/prev` continuation. Contains `@odata.nextLink` URLs (which include access tokens in query parameters — these expire in 1 hour). |
| `last-results.json` | No | Low | Short ID → Graph message ID mapping from the most recent `inbox` or `search` command. Contains Graph API message IDs (opaque strings, not email content). |
| `delta-<alias>.json` | No | Low | Microsoft Graph delta sync tokens for watch mode. Opaque strings that track change position. |

### 8.2 File Permissions

**Unix systems**: The `~/.outlook-cli/` directory should be restricted to the
owning user:

```bash
chmod 700 ~/.outlook-cli       # Directory: owner-only access
chmod 600 ~/.outlook-cli/*.enc # Cache files: owner read/write only
chmod 600 ~/.outlook-cli/accounts.json  # Config: owner only
```

**Windows**: The directory inherits ACLs from the user's home directory (`%USERPROFILE%`).
On standard Windows configurations, the home directory is accessible only to the
user and administrators.

**Note**: The code does not currently enforce file permissions programmatically
after writing cache files — it relies on the system umask (Unix) or inherited
ACLs (Windows). Since the cache files are encrypted, the impact of overly
permissive file modes is mitigated by the AES-256-GCM encryption layer.

### 8.3 SQLite Database

The operations database (`outlook-cli.db`) uses WAL (Write-Ahead Logging) mode
(`src/node/db/database.js`, lines 91-92) for safe concurrent access from multiple
CLI instances:

```javascript
db.pragma('journal_mode = WAL');
db.pragma('busy_timeout = 5000');
```

WAL mode allows multiple readers to operate simultaneously while a single writer
holds the database. The 5-second busy timeout prevents immediate failures when
two CLI invocations write concurrently.

**Data stored**: Operation type, timestamp, correlation ID, duration, account alias,
Graph endpoint, status (success/fail). **Not stored**: email content, message bodies,
token values, credentials.

---

## 9. Agent Gateway Security

### 9.1 Deployment Model

When used with OpenClaw/NanoClaw AI agent platforms, outlook-cli operates as a
**gateway process** that bridges email channels to the agent's message loop.

**Recommended two-account configuration**:

| Account | Mode | Purpose | Scopes |
|---|---|---|---|
| Primary (user's email) | `read-only` | Monitor inbox for inbound messages | `Mail.Read`, `Calendars.Read` |
| Agent (dedicated email) | `full` | Create drafts, respond to requests | `Mail.ReadWrite`, `Mail.Send` |

This separation ensures the agent cannot modify the user's primary mailbox. The
agent can only create drafts and send from its own dedicated address.

### 9.2 Gateway Script Security

The gateway scripts (`skill/openclaw/gateway.ps1`, `skill/nanoclaw/gateway.sh`)
automatically:

1. Start outlook-cli in webhook or polling mode
2. Pipe JSONL events to the agent's message loop
3. Handle Graph subscription management and renewal

**Webhook mode** uses Microsoft Graph change notifications (push), which require
an HTTPS endpoint. The gateway uses `cloudflared` (Cloudflare Tunnel) to expose
a local HTTP server without opening inbound ports. The tunnel provides TLS
termination.

**Polling mode** (fallback) polls the Graph API at configurable intervals. This
does not require any inbound network access.

### 9.3 Agent Command Restrictions

When invoked by an agent, outlook-cli commands include `--yes --json`:
- `--yes` bypasses interactive confirmation prompts (appropriate for programmatic use)
- `--json` produces structured output for parsing

The agent cannot escalate beyond the permissions granted by the account's scope set
and Azure App Registration. Even if the agent constructs arbitrary CLI commands,
the security layers in §6 (scope validation, write-guard, forbidden scopes) enforce
the permission boundaries.

### 9.4 PII Considerations

Email content passed to AI agents may contain personally identifiable information.
The planned PII redaction module (§6 of the implementation plan) will:
- Detect and tokenize email addresses, phone numbers, credit card numbers, and API keys
- Use `@redactpii/node` (Node.js) and `Microsoft.Extensions.Compliance.Redaction` + `ZeroRedact` (C#)
- Replace detected PII with tokens (`**REDACTED-1:email**`) before sending to the agent
- Maintain an in-memory mapping for reconstruction (never persisted to disk)
- Support custom recognizer patterns via `--redact-config`

### 9.5 COM Bridge Security Model

When the CLI is configured with `provider: "bridge"`, requests are routed through an HTTP bridge server instead of the Graph API. The bridge has its own security model distinct from the MSAL/OAuth flow:

**Authentication: HMAC-SHA256**
- Every HTTP request includes an `Authorization` header with a timestamp, nonce, and HMAC signature
- The HMAC is computed over `timestamp:nonce:method:path:body` using the shared secret
- Implementation: `src/bridge/Security/BridgeSecurity.cs`

**Replay protection:**
- Timestamp window: ±60 seconds (rejects requests with stale timestamps)
- Nonce tracking: bridge maintains a `HashSet<string>` of seen nonces and rejects duplicates
- Periodic cleanup: nonces older than 2 minutes are evicted to bound memory

**HMAC comparison:**
- Uses `CryptographicOperations.FixedTimeEquals()` — constant-time comparison to prevent timing attacks

**Access mode:**
- `read-only` mode is enforced in HTTP middleware — blocks all non-GET requests (POST/PATCH/DELETE return 403)
- This is separate from the CLI's own read-only account enforcement

**Send controls:**
- `allowedRecipients` / `blockedRecipients`: glob patterns matched against all recipient addresses
- `maxRecipients`: hard limit on total recipients per message
- `requireSubject`: blocks sends without a subject line
- Validation happens at send time (not draft creation) so drafts can be edited freely

**Threat model differences from Graph API:**

| Threat | Graph API Mitigation | Bridge Mitigation |
|---|---|---|
| Unauthorized access | OAuth 2.0 + Azure AD | HMAC shared secret |
| Token theft | Short-lived access tokens (1 hr) | No tokens — HMAC per-request |
| Replay attacks | OAuth nonce in PKCE | Timestamp + nonce tracking |
| Privilege escalation | Azure App Registration limits | Send controls + access mode |
| Data in transit | TLS to `graph.microsoft.com` | HTTP (deploy behind reverse proxy for TLS) |
| Compromised bridge host | N/A (no bridge) | Full access to Outlook — restrict network access |

**Residual risks specific to bridge:**
- The bridge host has full access to the Outlook mailbox via COM. A compromised bridge host exposes all email.
- HTTP transport (not HTTPS by default). Production deployments should use TLS via reverse proxy.
- The shared secret is symmetric — both parties hold the same key. Rotate periodically.

### 9.6 Bridge Secret Rotation

Rotating the HMAC shared secret is a critical operational procedure. Both the bridge server and ALL CLI clients must be updated simultaneously to avoid authentication failures.

**Rotation procedure:**

1. **Generate new secret**: Run `.\bridge-config.ps1` to generate a new cryptographically random secret
2. **Update bridge.json**: Replace `bridgeSecret` with the new value
3. **Stop and restart bridge**: `.\bridge-stop.ps1` then `.\bridge-start.ps1`
4. **Update ALL CLI clients**: Update `bridgeSecret` in each client's `accounts.json`
5. **Verify**: Run `outlook-cli account list --json` from each client to confirm connectivity

**Risk during rotation**: Between steps 3 and 4, CLI clients will receive 401 errors. Minimize this window by preparing the client configs before restarting the bridge.

**Automation recommendation**: Use a secrets manager (Azure Key Vault, HashiCorp Vault) to distribute the secret. The bridge-config.ps1 script can be extended to push to Key Vault.

> **For operational deployment guidance** (Task Scheduler setup, health monitoring, troubleshooting), see [docs/BRIDGE-DEPLOYMENT.md](BRIDGE-DEPLOYMENT.md).

---

## 10. Supply Chain & Dependencies

### 10.1 Node.js Dependencies

outlook-cli has **3 production dependencies** (`package.json`, lines 41-45):

| Package | Version | Publisher | Purpose | Security Notes |
|---|---|---|---|---|
| `@azure/msal-node` | ^5.1.2 | Microsoft | OAuth 2.0 / MSAL authentication | Official Microsoft Identity library. Handles PKCE, token refresh, cache serialization. No known critical CVEs. |
| `better-sqlite3` | ^12.9.0 | Joshua Wise | SQLite database access | Native C++ addon. Used only for operation logs and telemetry — not for token storage. Well-maintained with regular releases. |
| `commander` | ^14.0.3 | TJ Holowaychuk | CLI argument parsing | Standard Node.js CLI framework. No security-critical operations — only parses command-line flags. |

**Dev dependencies**: `vitest` ^4.1.4 (test runner only — not included in production).

**Cryptographic operations** use Node.js built-in `node:crypto` module — no
third-party crypto libraries. This module wraps OpenSSL, which is the standard
cryptographic implementation used by the Node.js runtime.

### 10.2 C# Dependencies

(`src/dotnet/OutlookCli.csproj`, lines 23-29):

| Package | Version | Publisher | Purpose | Security Notes |
|---|---|---|---|---|
| `Microsoft.Identity.Client` | 4.67.* | Microsoft | MSAL.NET authentication | Official Microsoft Identity library. Same PKCE/refresh logic as Node.js. |
| `Microsoft.Data.Sqlite.Core` | 8.* | Microsoft | SQLite data access | ADO.NET provider for SQLite. Used for operation logs only. |
| `SQLitePCLRaw.core` | 2.* | Eric Sink | SQLite native interop | Required for NativeAOT compatibility with `e_sqlite3` provider. |
| `SQLitePCLRaw.provider.e_sqlite3` | 2.* | Eric Sink | SQLite native provider | Explicit provider selection for NativeAOT (not bundle pattern). |
| `SQLitePCLRaw.lib.e_sqlite3` | 2.* | Eric Sink | SQLite native library | Contains the compiled SQLite native binary. |
| `System.CommandLine` | 2.0.5 | Microsoft | CLI argument parsing | Microsoft's CLI framework. Stable release. |

**Cryptographic operations** use `System.Security.Cryptography.AesGcm` and
`System.Security.Cryptography.Rfc2898DeriveBytes` — built-in .NET BCL classes.
No third-party crypto packages.

### 10.3 Supply Chain Mitigations

- **Minimal dependency surface**: 3 production packages (Node.js), 6 packages (C#)
- **No vendored code**: All dependencies installed via npm/NuGet from official registries
- **No custom crypto**: All encryption/hashing uses platform built-ins
- **Lock files**: `package-lock.json` pins exact dependency versions
- **Recommended CI practice**: Run `npm audit` and `dotnet list package --vulnerable`
  in CI pipelines to detect newly disclosed vulnerabilities

---

## 11. Compliance & Standards Mapping

### 11.1 Cryptographic Standards

| Standard | Application | Implementation |
|---|---|---|
| **NIST SP 800-38D** | AES-GCM mode of operation | `crypto.js` line 18: `aes-256-gcm` |
| **NIST SP 800-132** | Password-based key derivation | `crypto.js` line 31: `pbkdf2Sync()` with SHA-512 |
| **NIST SP 800-38D §5.2.1.1** | GCM IV length recommendation | `crypto.js` line 19: 12-byte (96-bit) IV |
| **OWASP 2023 Password Storage** | PBKDF2 iteration count | `crypto.js` line 23: 310,000 iterations |

### 11.2 OAuth 2.0 Standards

| Standard | Application | Implementation |
|---|---|---|
| **RFC 7636** | PKCE for public clients | `auth-flows.js` line 52: `generatePkceCodes()` with S256 |
| **RFC 8252** | OAuth 2.0 for Native Apps | Localhost redirect (line 50), system browser |
| **RFC 8252 §7.3** | Loopback redirect URIs | HTTP allowed for `127.0.0.1`/`::1` |
| **RFC 8628** | Device Authorization Grant | Device code flow for headless environments |
| **RFC 6750** | Bearer Token Usage | `client.js` line 211: `Authorization: Bearer ${token}` |

### 11.3 OWASP Top 10 Mapping (for CLI Tools)

| # | Category | Status | Evidence |
|---|---|---|---|
| A01 | Broken Access Control | ✅ Mitigated | 4-layer authorization (§6), forbidden scopes, read-only mode |
| A02 | Cryptographic Failures | ✅ Addressed | AES-256-GCM, PBKDF2-SHA512-310k, fresh salt/IV (§5) |
| A03 | Injection | ✅ Addressed | `encodeURIComponent()` for user paths (§7.5), parameterized SQL |
| A04 | Insecure Design | ✅ Addressed | Defense-in-depth architecture, threat model (§3) |
| A05 | Security Misconfiguration | ✅ Mitigated | Sensible defaults, forbidden scope catch (§6.3) |
| A06 | Vulnerable Components | ✅ Addressed | Minimal dependencies, all reputable (§10) |
| A07 | Authentication Failures | ✅ Addressed | MSAL handles auth, proper error classification (§4.3) |
| A08 | Data Integrity Failures | ✅ Addressed | GCM authentication tag, no unsigned updates |
| A09 | Logging & Monitoring | ⚠️ Partial | Operation logging exists; token refresh telemetry could be expanded |
| A10 | Server-Side Request Forgery | ✅ N/A | Fixed Graph API URL, no user-controlled endpoints |

### 11.4 Data Handling

outlook-cli processes Microsoft 365 email, calendar, and contact data. This data
resides in Microsoft's cloud infrastructure, which holds SOC 2 Type II, ISO 27001,
and HIPAA BAA certifications. outlook-cli does not independently store email content —
it reads from and writes to the Graph API in real time. The only persistent data
is the token cache (encrypted), operation logs (no email content), and delta sync
tokens (opaque strings).

---

## 12. Known Limitations & Residual Risk

### 12.1 Machine-Derived Passphrase (Low Risk)

**What**: The default passphrase (`outlook-cli:<user>@<host>:<alias>`) is predictable
if the attacker knows the username, hostname, and account alias.

**Why accepted**: An attacker with this knowledge already has local access to the
machine, where simpler attack vectors exist (process memory, keylogging). The
PBKDF2 slowdown (~100ms/attempt) prevents rapid brute-force. The env var override
is available for higher-security deployments.

**Mitigation**: Set `OUTLOOK_CLI_PASSPHRASE` via a secrets manager in production.

### 12.2 No Programmatic File Permission Enforcement (Low Risk)

**What**: Cache files are written using the system's default umask. On misconfigured
systems, they could be world-readable.

**Why accepted**: The files are encrypted with AES-256-GCM. Even if readable, they
are useless without the passphrase. Home directories on properly configured systems
are already restricted to the owning user.

**Mitigation**: Document recommended `chmod` settings. Consider adding explicit
`chmod 600` in a future release for defense-in-depth.

### 12.3 Localhost HTTP Redirect (Accepted per Spec)

**What**: The PKCE authentication flow uses `http://localhost:53847/callback`
(plain HTTP, not HTTPS).

**Why accepted**: RFC 8252 §7.3 explicitly allows HTTP for loopback redirect URIs
in native applications. The authorization code is single-use, short-lived (~1 minute),
and cryptographically bound to the PKCE verifier. A localhost listener is only
accessible from the local machine.

### 12.4 No Automatic Token Revocation on Uninstall

**What**: Deleting the outlook-cli binary does not revoke or delete cached tokens.
The encrypted cache files remain in `~/.outlook-cli/`.

**Mitigation**: Users should run `outlook-cli auth logout` before uninstalling.
The refresh token also expires naturally after ~90 days of inactivity.

### 12.5 page-state.json Contains @odata.nextLink URLs

**What**: `page-state.json` stores Graph API `@odata.nextLink` URLs, which may
contain short-lived access tokens as query parameters.

**Why accepted**: These tokens expire within 1 hour. The file is stored in the
user's home directory alongside the encrypted token cache. An attacker who can
read this file can likely also read the (more valuable) encrypted cache file.

---

## 13. Recommendations for Enterprise Deployment

### 13.1 Critical (Must Do)

1. **Set `OUTLOOK_CLI_PASSPHRASE`** via Azure Key Vault, HashiCorp Vault, or your
   organization's secrets management system. Do not rely on machine-derived passphrases
   in shared or multi-user environments.

2. **Use the NativeAOT binary** (`publish/win-x64/outlook-cli.exe`) in production.
   It has no runtime dependencies, a smaller attack surface (single file, trimmed),
   and ~10MB footprint.

3. **Configure read-only mode** for monitoring accounts. Set `mode: "read-only"` in
   `accounts.json` for any account that should only observe, not modify.

4. **Review Azure App Registration** at [portal.azure.com](https://portal.azure.com)
   quarterly. Verify that `Mail.ReadWrite.All` is not present in API permissions.

5. **Restrict `send_to` lists** for agent accounts. In `accounts.json`, specify
   the exact email addresses the account is allowed to send to.

### 13.2 Recommended

6. **Enable telemetry** (`OUTLOOK_CLI_TELEMETRY=1`) for production monitoring.
   Telemetry records Graph API latency, error rates, and command durations to the
   local SQLite database. Export this data to your monitoring system.

7. **Run `outlook-cli doctor`** periodically (or in CI) to validate configuration:
   token freshness, scope correctness, Graph API connectivity, database integrity.

8. **Lock down `~/.outlook-cli/` permissions** on Unix:
   ```bash
   chmod 700 ~/.outlook-cli && chmod 600 ~/.outlook-cli/*.enc
   ```

9. **Use device code flow** for shared machines or containers where opening a
   browser is not possible: `outlook-cli auth login --device-code`

10. **Rotate tokens** quarterly by running `outlook-cli auth logout && outlook-cli auth login`.
    This invalidates the cached refresh token and issues a new one.

### 13.3 For CI/CD Pipelines

11. **Store account configuration as encrypted secrets** in your CI system (GitHub
    Secrets, Azure DevOps Variable Groups). Inject `OUTLOOK_CLI_PASSPHRASE` and
    account configuration at runtime.

12. **Run `npm audit` / `dotnet list package --vulnerable`** in CI to detect
    newly disclosed dependency vulnerabilities.

13. **Use read-only accounts** for CI monitoring tasks. Only use write-capable
    accounts for explicitly approved automation workflows.

### 13.4 Operational Security Monitoring

**Bridge-specific monitoring:**
- Poll `/health` endpoint every 60 seconds — alert on `status != "ok"` or `outlook != "connected"`
- Monitor bridge process uptime — unexpected restarts may indicate COM failures
- Track HMAC auth failures (401 responses) — spike may indicate secret compromise or misconfiguration
- Monitor bridge log output for error patterns

**Token and auth monitoring:**
- Watch for AADSTS70000 errors (rate limit/abuse detection) — indicates token request storms
- Monitor token cache file timestamps — stale cache may indicate auth failures being silently ignored
- Track `auth login` frequency — excessive re-auth may indicate token storage issues

**File integrity monitoring:**
- `~/.outlook-cli/accounts.json` — changes should be intentional and audited
- `~/.outlook-cli/bridge.json` — secret changes should follow rotation procedure (§9.6)
- `~/.outlook-cli/cache-*.enc` — presence indicates active authentication

---

## Appendix A: References

| Reference | URL |
|---|---|
| NIST SP 800-38D (AES-GCM) | https://csrc.nist.gov/pubs/sp/800/38/d/final |
| NIST SP 800-132 (PBKDF2) | https://csrc.nist.gov/pubs/sp/800/132/final |
| RFC 7636 (PKCE) | https://datatracker.ietf.org/doc/html/rfc7636 |
| RFC 8252 (OAuth 2.0 for Native Apps) | https://datatracker.ietf.org/doc/html/rfc8252 |
| RFC 8628 (Device Authorization Grant) | https://datatracker.ietf.org/doc/html/rfc8628 |
| RFC 6750 (Bearer Token Usage) | https://datatracker.ietf.org/doc/html/rfc6750 |
| OWASP Password Storage Cheat Sheet | https://cheatsheetseries.owasp.org/cheatsheets/Password_Storage_Cheat_Sheet.html |
| OWASP Key Management Cheat Sheet | https://cheatsheetseries.owasp.org/cheatsheets/Key_Management_Cheat_Sheet.html |
| OWASP Top 10 (2021) | https://owasp.org/Top10/ |
| Microsoft Graph API Reference | https://learn.microsoft.com/graph/api/overview |
| MSAL.js Documentation | https://learn.microsoft.com/entra/msal/js/ |
| MSAL.NET Documentation | https://learn.microsoft.com/entra/msal/dotnet/ |

## Appendix B: Code File Index

| File | Lines | Security Role |
|---|---|---|
| `src/node/security/crypto.js` | 1-147 | AES-256-GCM encryption/decryption, PBKDF2 key derivation, passphrase resolution |
| `src/node/security/token-validator.js` | 1-144 | JWT decode, forbidden scope check, dual-layer validation |
| `src/node/security/write-guard.js` | 1-33 | Read-only account enforcement at CLI layer |
| `src/node/security/permissions.js` | 1-196 | Configurable permission resolution with inheritance |
| `src/node/auth/msal-client.js` | 1-204 | MSAL configuration, scope lists, token acquisition |
| `src/node/auth/auth-flows.js` | 1-180 | PKCE flow, device code flow, localhost redirect server |
| `src/node/auth/token-cache.js` | 1-79 | MSAL cache plugin, encrypt-on-write, decrypt-on-read |
| `src/node/graph/client.js` | 1-392 | Graph API HTTP client, retry logic, timeout, telemetry |
| `src/node/accounts/manager.js` | 1-222 | Account configuration, read-only mode, aliases |
| `src/node/db/database.js` | 1-100 | SQLite WAL mode, operation logging schema |
| `src/dotnet/Security/CryptoService.cs` | 1-150 | C# AES-256-GCM encryption (interoperable) |
| `src/dotnet/Security/TokenValidator.cs` | 1-197 | C# forbidden scope validation |
| `src/dotnet/Auth/MsalClientFactory.cs` | 1-175 | C# MSAL configuration and scopes |
| `src/dotnet/Graph/GraphClient.cs` | 1-300+ | C# Graph API client with retry logic |
| `src/dotnet/Accounts/AccountManager.cs` | 1-266 | C# account management |
| `src/bridge/Security/BridgeSecurity.cs` | 1-200+ | HMAC-SHA256 signing, nonce tracking, replay protection |
| `src/bridge/Program.cs` | 1-400+ | Bridge HTTP server, security middleware, send controls validation |
| `src/bridge/Com/OutlookWrapper.cs` | 1-500+ | Outlook COM automation wrapper — all operations |
| `src/dotnet/Providers/BridgeMailProvider.cs` | 1-250+ | CLI bridge HTTP client for mail operations |
| `src/dotnet/Providers/ProviderFactory.cs` | 1-100+ | Provider routing (graph vs bridge) |
