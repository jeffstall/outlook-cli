# OpenClaw Outlook Skill — Project Plan

## Purpose

Build a custom OpenClaw skill that integrates with Microsoft Outlook via the Microsoft Graph REST API. This skill handles email, calendar, and appointments. It is intentionally NOT published to ClawHub and is installed locally via symlink. We build our own because roughly 12% of ClawHub skills have been found to be actively malicious (Koi Security audit, Feb 2026), and existing Outlook skills request Mail.Send — which we refuse to grant.

## Who This Document Is For

This is a plan file for a coding AI instance. It contains all architectural decisions, security constraints, API details, and cost context needed to implement the project from scratch. The implementer has unlimited tokens and time. Build it right.

---

## Non-Negotiable Security Requirements

These are hard constraints. Do not compromise on any of them.

1. **The Azure app registration MUST NOT include Mail.Send.** The token physically cannot send email. This is the primary security boundary — it's enforced at Microsoft's identity platform, not our code. As defense-in-depth, the code should also decode every access token JWT and reject any containing Mail.Send in the `scp` claim.

2. **All write operations go through algorithmic confirmation UI.** "Algorithmic" means the confirmation text is rendered by static template code that reads fields directly from the Graph API request payload. The LLM never generates, modifies, or summarizes the confirmation. What the user sees IS the payload. This prevents prompt injection from misrepresenting what an operation does.

3. **TOCTOU protection via HMAC hashing.** When a confirmation is generated, HMAC-SHA256 the serialized payload (with sorted keys for determinism). Display a short hash (first 8 hex chars) to the user. Before executing on YES, re-hash the payload and compare. If mismatch, reject. This prevents the payload from being modified between confirmation and execution.

4. **Token isolation.** The OAuth refresh token is managed by a separate token service process. The skill process connects via Unix socket and receives only short-lived (1-hour) access tokens. The refresh token is encrypted at rest using AES-256-GCM with a PBKDF2-derived key (310,000 iterations minimum). File permissions 600.

5. **Email writes create drafts only.** POST to `/me/messages` creates a draft in the Drafts folder. The user opens Outlook and clicks Send. There is no `outlook-send` tool. The tool doesn't exist because the permission doesn't exist.

6. **No ClawHub publication.** Installed via local symlink to `~/.openclaw/skills/outlook/`.

---

## Microsoft Graph API Reference

Base URL: `https://graph.microsoft.com/v1.0`

### Authentication

Use **delegated access with PKCE** (Proof Key for Code Exchange) via the `@azure/msal-node` library (`PublicClientApplication`). No client secret — PKCE is a public client flow. Request `offline_access` scope for a refresh token so the skill can renew tokens silently without re-prompting.

The interactive auth is a one-time flow: start a localhost HTTP server on port 3847, open the Microsoft login URL in a browser, receive the auth code via redirect to `http://localhost:3847/callback`, exchange it for tokens using the PKCE verifier.

After initial auth, silent renewal happens via `acquireTokenSilent()` using the MSAL token cache (which contains the refresh token). Refresh tokens have a ~90-day rolling lifetime.

### Scopes to Request

```
User.Read  Mail.Read  Mail.ReadWrite  Calendars.Read  Calendars.ReadWrite  offline_access
```

Do NOT request: `Mail.Send`, `Mail.ReadWrite.All`, `Calendars.ReadWrite.All`, `Mail.Send.Shared`.

### Azure App Registration

- Register at portal.azure.com → Microsoft Entra ID → App registrations
- Platform: "Mobile and desktop applications" (NOT Web)
- Redirect URI: `http://localhost:3847/callback`
- "Allow public client flows": YES
- No client secret. Zero.
- App registration and standard Graph API calls are free. No Azure subscription cost. The only cost is the user's existing M365/Outlook license.

### Key Mail Endpoints

| Operation | Method | Endpoint | Permission | Notes |
|---|---|---|---|---|
| List inbox | GET | `/me/mailFolders/Inbox/messages?$top=25&$select=id,subject,from,receivedDateTime,bodyPreview,isRead,importance,flag` | Mail.Read | Use `$orderby=receivedDateTime desc` |
| Read message | GET | `/me/messages/{id}` | Mail.Read | Request `Prefer: outlook.body-content-type="text"` header for plain text |
| Search | GET | `/me/messages?$search="keyword"` | Mail.Read | Searches subject, body, addresses |
| List folders | GET | `/me/mailFolders?$top=100` | Mail.Read | Well-known names: Inbox, Drafts, SentItems, DeletedItems, Archive |
| Create draft | POST | `/me/messages` | Mail.ReadWrite | Body: `{subject, body: {contentType, content}, toRecipients: [{emailAddress: {address}}]}`. Creates in Drafts with `isDraft: true`. |
| Create reply draft | POST | `/me/messages/{id}/createReply` | Mail.ReadWrite | Returns draft with correct In-Reply-To headers. Then PATCH body. |
| Create reply-all draft | POST | `/me/messages/{id}/createReplyAll` | Mail.ReadWrite | Same pattern as reply. |
| Create forward draft | POST | `/me/messages/{id}/createForward` | Mail.ReadWrite | Then PATCH to add recipients and comment. |
| Move message | POST | `/me/messages/{id}/move` | Mail.ReadWrite | Body: `{destinationId: "folder-id"}` |
| Mark read/unread | PATCH | `/me/messages/{id}` | Mail.ReadWrite | Body: `{isRead: true/false}` |
| Flag message | PATCH | `/me/messages/{id}` | Mail.ReadWrite | Body: `{flag: {flagStatus: "flagged"}}` |
| Send draft | POST | `/me/messages/{id}/send` | **Mail.Send** | **WE DO NOT IMPLEMENT THIS.** |
| Attachments metadata | GET | `/me/messages/{id}/attachments?$select=id,name,contentType,size` | Mail.Read | Metadata only, not content. |

### Key Calendar Endpoints

| Operation | Method | Endpoint | Permission |
|---|---|---|---|
| List events (expanded recurrences) | GET | `/me/calendarView?startDateTime=...&endDateTime=...` | Calendars.Read |
| Read event | GET | `/me/events/{id}` | Calendars.Read |
| Today's events | GET | calendarView with today's start/end | Calendars.Read |
| Free/busy | POST | `/me/calendar/getSchedule` | Calendars.Read |
| List calendars | GET | `/me/calendars` | Calendars.Read |
| Create event | POST | `/me/events` | Calendars.ReadWrite |
| Modify event | PATCH | `/me/events/{id}` | Calendars.ReadWrite |
| Accept invite | POST | `/me/events/{id}/accept` | Calendars.ReadWrite |
| Tentative | POST | `/me/events/{id}/tentativelyAccept` | Calendars.ReadWrite |
| Decline | POST | `/me/events/{id}/decline` | Calendars.ReadWrite |

Event datetimes use `{dateTime: "ISO8601", timeZone: "America/Los_Angeles"}` format.

### Contacts (Read-Only)

- Personal contacts: `GET /me/contacts?$filter=contains(displayName, 'query')`
- People/GAL: `GET /me/people?$search="query"` (relevance-ranked)

---

## Architecture

### Components

1. **Token Service** — Standalone Node.js process. Manages MSAL PKCE auth, encrypted token storage, silent renewal. Exposes a Unix socket (`/tmp/openclaw-outlook-token.sock`). Protocol: newline-delimited JSON. Request `{"action": "getToken"}`, response `{"ok": true, "accessToken": "..."}`. Also supports `{"action": "status"}`.

2. **Graph Client** — HTTP module that gets tokens from the token service socket and makes authenticated `fetch()` calls to graph.microsoft.com. Handles 401 (token expired), 429 (rate limited with Retry-After), pagination (`@odata.nextLink`).

3. **Confirmation Engine** — Manages pending confirmations. Each write operation: generates template-based confirmation text → delivers to user (Telegram or console) → waits for YES/NO/DETAILS → verifies HMAC hash → executes or cancels. Max 5 pending. 5-minute timeout with auto-cancel.

4. **LLM Router** — Routes processing tasks to configurable LLM providers. Supports Ollama (`/api/chat`) and OpenAI-compatible (`/v1/chat/completions`) endpoints. Config maps task types (email-summarize, email-classify, email-draft-compose, calendar-parse, calendar-summarize) to provider + model + system prompt + max tokens. This is independent of OpenClaw's main orchestration LLM.

5. **Skill Tools** — OpenClaw tool definitions. ~22 tools total: 6 mail-read, 3 mail-write, 6 calendar-read, 3 calendar-write, 1 contacts, 3 confirmation management. Each tool has name, description, JSON Schema parameters, and an execute function.

### Data Flow

```
User (via Telegram) → OpenClaw Gateway → LLM (orchestration) → Skill Tool
  → [if read] Graph Client → Token Service (socket) → Graph API → response
  → [if write] LLM Router (compose draft) → Confirmation Engine (template + HMAC)
    → Telegram (show confirmation) → User responds YES
    → Hash verify → Graph Client → Token Service → Graph API → response
```

### Tool List

**Mail Read (no confirmation):** outlook_mail_inbox, outlook_mail_read, outlook_mail_search, outlook_mail_folders, outlook_mail_summarize (local LLM), outlook_mail_classify (local LLM)

**Mail Write (confirmation required):** outlook_mail_draft, outlook_mail_reply_draft, outlook_mail_move

**Calendar Read (no confirmation):** outlook_calendar_today, outlook_calendar_week, outlook_calendar_events, outlook_calendar_read, outlook_calendar_freebusy, outlook_calendar_summarize (local LLM)

**Calendar Write (confirmation required):** outlook_calendar_create, outlook_calendar_modify, outlook_calendar_respond

**Other:** outlook_contacts_search, outlook_confirm, outlook_pending, outlook_cancel_all

---

## Configuration Design

Two config sources:

1. `.env` — Secrets and connection strings: AZURE_CLIENT_ID, AZURE_TENANT_ID, AZURE_REDIRECT_URI, TOKEN_SOCKET_PATH, TOKEN_STORE_PATH, CONFIRMATION_HMAC_SECRET, OLLAMA_BASE_URL, LOG_LEVEL. Never committed to git.

2. `config/config.json` — Feature flags and behavior: permissions (which operations are enabled, mail.send is always false), confirmation settings (which ops require it, timeout, max pending), LLM provider definitions and routing rules, mail defaults (count, fields, sort), calendar defaults (timezone, working hours, days ahead), security (rate limits, audit logging).

Provide a JSON Schema for config validation and a `default-config.json` as the starting template.

---

## Confirmation Templates

Each write operation type gets a static template function. The function takes the API payload and HMAC secret, returns `{hash: string, text: string}`. Examples of what the text looks like:

```
📧 CREATE DRAFT [A1B2C3D4]
─────────────────────────
To:      bob@example.com
Cc:      carol@example.com
Subject: Project Update
Priority: high
─────────────────────────
Body preview:
Here is the update on the project...
─────────────────────────
This creates a DRAFT. It will NOT be sent.

Reply YES to create draft, NO to cancel.
```

The `[A1B2C3D4]` is `shortHash(hmac)` — first 8 hex chars uppercase. The To/Subject/Body values come directly from the payload object, not from the LLM's description. Build templates for: createDraft, createReplyDraft, createForwardDraft, moveMessage, bulkMove, createEvent, modifyEvent, respondToInvite, markRead, flag.

---

## Multi-User Support

Each user gets their own `.env`, `config.json`, token store, and token service instance. The code is identical — only configuration differs. Users can share the same Azure app registration (client ID) since each authenticates with their own Microsoft account and gets their own tokens. Document this in a MULTI-USER-GUIDE.

For delegate access: a service account authenticates once, users grant it delegate rights. The skill accesses mailboxes via `/users/{their-email}/messages` instead of `/me/messages`. Requires Mail.Read.Shared and Mail.ReadWrite.Shared scopes.

---

## Cost Summary

| Component | Monthly Cost |
|---|---|
| Azure app registration | $0 (free forever) |
| Graph API calls (mail, calendar, contacts) | $0 (covered by existing M365 license) |
| Ollama (local LLM) | $0 (runs on existing hardware) |
| Cloud LLM tokens (if used for composition) | $2–10 depending on volume |
| VM compute | $0 (existing infrastructure) |
| **Total** | **$2–10/month** (cloud LLM only) |

Metered Graph APIs exist but only apply to Microsoft Graph Data Connect and certain Teams export APIs — not to standard mail/calendar/contacts endpoints.

---

## Network Requirements

Outbound HTTPS to these domains (add to Squid allowlist if using egress proxy):
- `graph.microsoft.com` — All API calls
- `login.microsoftonline.com` — OAuth token exchange and refresh
- `login.live.com` — Personal Microsoft account auth

---

## Technology Stack

- Node.js 18+ (ESM modules)
- `@azure/msal-node` — MSAL library for PKCE auth
- `dotenv` — Environment variable loading
- Node built-in `crypto` — AES-256-GCM encryption, HMAC-SHA256, PBKDF2
- Node built-in `net` — Unix socket for token service
- Node built-in `fetch` — HTTP calls to Graph API and LLM providers (available in Node 18+)
- No other dependencies. Two npm packages total.

---

## Deliverables

The implementer should produce:

1. **Working code** for all 5 components (token service, graph client, confirmation engine, LLM router, skill tools)
2. **Config files** — `.env.example`, `default-config.json`, `config.schema.json`, `skill.json`
3. **Scripts** — Azure setup guide (interactive instructions, not automation), skill installer (symlink to ~/.openclaw/skills/), token rotation helper
4. **Tests** — Unit tests for crypto (encrypt/decrypt roundtrip, tamper detection, wrong passphrase rejection), unit tests for confirmation (HMAC determinism, TOCTOU detection, template output verification), integration test for Graph API connection (token service → get token → call /me → verify Mail.Send is blocked)
5. **Documentation** — Setup guide (step-by-step Azure registration + local config), testing/validation guide, multi-user deployment guide, security model document, LLM configuration guide

## Development Phases

**Phase 1 (get tokens flowing):** Azure app registration, MSAL PKCE auth flow, encrypted token storage, token service on Unix socket. Test: can you get a token and call `GET /me`?

**Phase 2 (read operations):** Graph client, mail read tools (inbox/read/search/folders), calendar read tools (today/week/events/freebusy). Test: ask the agent "what's in my inbox?" and get real data.

**Phase 3 (LLM integration):** Router with Ollama and OpenAI-compatible providers, email summarize/classify, calendar parse/summarize. Test: "summarize my last 5 emails" works with local model.

**Phase 4 (write operations + confirmation):** Draft creation, reply drafts, calendar event creation, confirmation engine with templates and HMAC. Test: "draft a reply to X" → shows confirmation → YES → draft appears in Outlook.

**Phase 5 (hardening):** Rate limiting, audit logging, config validation, error handling for all Graph API error codes (401/403/429/5xx), systemd service file for token service, full test suite.
