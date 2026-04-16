# Multi-Account Guide

`outlook-cli` supports multiple Microsoft accounts simultaneously. Each account is identified by an alias and maintains its own encrypted token cache.

## Adding Accounts

```bash
# Add a personal Outlook account
outlook-cli account add personal --client-id YOUR_CLIENT_ID

# Add a work/school account (specific tenant)
outlook-cli account add work --client-id YOUR_CLIENT_ID --tenant YOUR_TENANT_ID

# Add another account with the same client ID (different Microsoft login)
outlook-cli account add shared --client-id YOUR_CLIENT_ID
```

Multiple accounts can share the same Azure App Registration (client ID). Each account authenticates separately with its own Microsoft credentials.

## Authenticating Accounts

```bash
# Login to the personal account (browser)
outlook-cli auth login --account personal

# Login to work account on a headless VM
outlook-cli auth login --account work --device-code
```

## Setting a Default Account

```bash
outlook-cli account set-default personal
```

The default account is used when `--account` is not specified.

## Using Specific Accounts

Add `--account <alias>` to any command:

```bash
# Check personal inbox
outlook-cli mail inbox --account personal

# Check work inbox
outlook-cli mail inbox --account work

# Search across accounts (run separately)
outlook-cli mail search "project update" --account personal
outlook-cli mail search "project update" --account work
```

## Listing Accounts

```bash
outlook-cli account list
```

Output:
```
Accounts:
  personal (default) — user@outlook.com [common]
  work — user@company.com [tenant-id-here]
```

## Removing Accounts

```bash
outlook-cli account remove work
```

This removes the account configuration and its encrypted token cache.

## How It Works

### Storage Location

All account data is stored in `~/.outlook-cli/`:

```
~/.outlook-cli/
├── accounts.json          # Account registry (aliases, email, tenant, client ID)
├── cache-personal.enc     # Encrypted MSAL token cache (personal account)
├── cache-work.enc         # Encrypted MSAL token cache (work account)
└── config.json            # Optional global config
```

### Token Isolation

Each account has its own encrypted cache file. Encryption uses AES-256-GCM with PBKDF2 key derivation (310,000 iterations). The encryption key is derived per-account, so decrypting one account's cache doesn't expose another's.

### Token Lifecycle

- **Access tokens**: Valid for ~1 hour, automatically refreshed
- **Refresh tokens**: ~90-day rolling lifetime, stored in encrypted cache
- **Re-authentication**: Required if refresh token expires (after ~90 days of inactivity)

## Work/School Accounts (Azure AD)

For organizational accounts, you may need:

1. **Specific tenant ID** — get it from your IT admin or Azure Portal
2. **Admin consent** — some organizations require admin approval for new apps
3. **Conditional access** — the device may need to meet compliance policies

```bash
# Use a specific tenant
outlook-cli account add work --client-id CLIENT_ID --tenant TENANT_ID

# Authenticate
outlook-cli auth login --account work
```

## Exchange On-Premises

`outlook-cli` uses Microsoft Graph, which requires cloud-connected Exchange. Pure on-premises Exchange without hybrid connectivity is not supported.

## JSON Output for Scripting

All account commands support `--json`:

```bash
outlook-cli account list --json
```

```json
{
  "accounts": [
    { "alias": "personal", "email": "user@outlook.com", "tenantId": "common" },
    { "alias": "work", "email": "user@company.com", "tenantId": "xxx-xxx" }
  ],
  "defaultAccount": "personal"
}
```
