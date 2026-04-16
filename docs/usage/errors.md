# Error Codes and Troubleshooting

outlook-cli produces structured error messages with clear remediation steps. This reference documents every error category, its cause, and how to fix it.

---

## Exit Codes

| Code | Meaning |
|------|---------|
| 0 | Success |
| 1 | General error (authentication, network, invalid arguments) |

---

## Authentication Errors

### `No valid token for account "<alias>"`

**Cause:** The token cache for this account is empty or the cached tokens have expired and could not be refreshed. This happens when:
- You haven't logged in yet
- The refresh token has expired (typically after 90 days of inactivity)
- The cache file was deleted or encrypted with a different passphrase (e.g., moved to a different machine)

**Fix:**
```bash
outlook-cli auth login --account <alias>
```

### `Could not decrypt token cache for "<alias>"`

**Cause:** The encrypted cache file (`~/.outlook-cli/cache-<alias>.enc`) exists but cannot be decrypted. Common causes:
- Running on a different machine (machine-derived passphrase uses `username@hostname`)
- Changed the `OUTLOOK_CLI_PASSPHRASE` environment variable
- Corrupt cache file

**Behavior:** outlook-cli logs a warning and starts with an empty cache. You need to re-authenticate.

**Fix:**
```bash
outlook-cli auth login --account <alias>
```

**Prevention:** Set `OUTLOOK_CLI_PASSPHRASE` explicitly in shared or CI environments so the passphrase doesn't depend on machine identity. See [self-hosting.md](../self-hosting.md) for details.

### `Account "<alias>" not found`

**Cause:** The specified `--account` alias doesn't exist in `~/.outlook-cli/accounts.json`.

**Fix:**
```bash
outlook-cli account list                  # See available accounts
outlook-cli auth login --account <alias>  # Create a new one
```

### `Re-authentication required` / `New permissions required`

**Cause:** A CLI update added new API permissions (scopes). Your cached token was granted with fewer scopes than the current version needs. MSAL cannot silently upgrade tokens — a fresh interactive login is required to consent to the new permissions.

**This is expected after upgrading** outlook-cli to a version that adds new features (e.g., OneDrive support added `Files.Read` and `Files.ReadWrite` scopes). It is a one-time requirement per account.

**Fix:**
```bash
outlook-cli auth login --account <alias>
```

**If using Azure App Registration in enterprise:** Your Azure admin may also need to grant admin consent for the new permissions in the App Registration portal before users can consent.

**Technical detail:** MSAL's `acquireTokenSilent` compares requested scopes against the cached token's scopes. If the requested set is broader, it throws `InteractionRequiredAuthError` (Node.js) or `MsalUiRequiredException` (C#). There is no automatic incremental consent flow for silent token acquisition.

### `API scopes not authorized in Azure App Registration`

**Cause (AUTH_SCOPES_UNAUTHORIZED):** The CLI requested API scopes that are not configured in the Azure App Registration. For example, if the app registration doesn't have `Files.Read` permission and the CLI requests it, Azure AD rejects the entire token request.

**Fix:**
1. Re-authenticate: `outlook-cli auth login --account <alias>`
2. If the error persists, add the missing permissions in Azure Portal → App registrations → your app → API permissions
3. Grant admin consent if required by your organization

**Note:** OneDrive/Files scopes are opt-in. They are not included in the default scope list. To use OneDrive features, you must first add `Files.Read` and/or `Files.ReadWrite` permissions to your Azure App Registration, then configure custom scopes for your account.

### `Too many authentication attempts` (rate limited)

**Cause (AUTH_RATE_LIMITED):** Microsoft Entra ID detected too many token requests in a short period and activated abuse protection (AADSTS70000). This is temporary.

**Common triggers:**
- Rapid repeated CLI invocations (e.g., in a tight script loop)
- Multiple failed authentication attempts
- Re-authenticating many accounts in quick succession

**Fix:** Wait 5–10 minutes, then try again. If the problem persists:
```bash
outlook-cli auth login --account <alias>
```

**Prevention:** Add delays between CLI calls in automation scripts. Use `--json` output and cache results instead of re-querying.

---

## Permission Errors

### `Account "<alias>" is read-only. Cannot <operation>.`

**Cause:** The account is configured with `mode: "read-only"` in accounts.json. Read-only accounts cannot perform write operations (draft, send, reply, forward, move, delete, flag, mark-read).

**Fix:** Either use a different account or change the account mode:
```bash
outlook-cli account set <alias> --mode full
```

### `FORBIDDEN_SCOPE_DETECTED: Token contains forbidden scope`

**Cause:** The token acquired from Azure AD contains `Mail.ReadWrite.All` (application-level access to all mailboxes), which is permanently blocked as a safety measure. This usually means the Azure App Registration has been configured with application permissions instead of delegated permissions.

**Fix:** In Azure Portal → App Registration → API Permissions, ensure only **delegated** permissions are listed. Remove any application-level permissions. See [SECURITY-DESIGN.md](../SECURITY-DESIGN.md) §5 for details.

---

## Microsoft Graph API Errors

### `401 Unauthorized`

**Cause:** The access token is invalid or expired. outlook-cli automatically retries once with a fresh token.

**If the retry also fails:** The refresh token may be expired. Re-authenticate:
```bash
outlook-cli auth login --account <alias>
```

### `403 Forbidden`

**Cause:** The authenticated user doesn't have permission for this operation. Common scenarios:
- Trying to access another user's mailbox without delegate access permissions
- The Azure App Registration doesn't have the required scope
- Organizational policies restrict the operation

**Fix:** Check the [scopes table in SECURITY.md](../SECURITY.md) to verify the operation requires a scope your account has.

### `404 Not Found`

**Cause:** The requested resource doesn't exist. Common scenarios:
- Message ID is invalid or the message was deleted
- Folder name is misspelled (folder names are case-sensitive)
- Contact doesn't exist

**Fix:** Use `mail inbox` or `mail search` to get fresh message IDs. Use `mail folders` to see exact folder names.

### `429 Too Many Requests`

**Cause:** Microsoft Graph rate limiting. outlook-cli automatically waits for the duration specified in the `Retry-After` header and retries.

**If it persists:** You're making too many requests too quickly. Add delays between operations in scripts, or reduce `--top` to fetch fewer items per request.

### `Network timeout (30s)`

**Cause:** The request to Microsoft Graph didn't complete within 30 seconds. This can happen with:
- Very large email bodies or attachment downloads
- Network connectivity issues
- Microsoft Graph service degradation

**Fix:** Check your network connection. For large operations, try again. If the issue persists, check [Microsoft 365 Service Health](https://status.office365.com/).

---

## Configuration Errors

### `No accounts configured`

**Cause:** No accounts exist in `~/.outlook-cli/accounts.json`.

**Fix:**
```bash
outlook-cli auth login
```

This creates a default account with Microsoft's common tenant.

### `Multiple accounts found. Specify --account`

**Cause:** You have multiple accounts configured but didn't specify which one to use.

**Fix:**
```bash
outlook-cli account list                      # See available accounts
outlook-cli mail inbox --account <alias>      # Specify the account
outlook-cli account set-default <alias>       # Or set a default
```

---

## Command-Specific Errors

### `messageId is required`

**Cause:** Commands like `mail read`, `mail reply`, `mail attachments` require a message ID argument.

**Fix:**
```bash
outlook-cli mail inbox         # Get message IDs (1, 2, 3...)
outlook-cli mail read 1        # Use the short ID
```

### `--to is required` / `--subject is required`

**Cause:** `mail draft` requires at minimum a recipient and subject.

**Fix:** Provide both flags, or use `--input` with a JSON file that includes them.

### `Attachment has no downloadable content`

**Cause:** The attachment exists but doesn't have downloadable binary content. This can happen with reference attachments (links to cloud files) or item attachments (embedded messages).

**Fix:** Only file attachments have `contentBytes`. Check the attachment type in JSON output.

---

## Diagnostic Commands

When errors persist, use the diagnostic commands to investigate:

```bash
outlook-cli doctor             # Check system health, connectivity, config
outlook-cli telemetry summary  # View recent API call statistics
outlook-cli log summary        # View recent operation logs
outlook-cli log show <corrId>  # Inspect a specific operation
```

See [diagnostics.md](diagnostics.md) for full details on logs and telemetry.
