# Account Commands

Manage multiple Microsoft accounts. Each account has an alias (short name), a client ID, and optionally a tenant ID. You can switch between accounts using `--account <alias>` on any command.

Every account command accepts [global options](README.md#global-options) (`--format`, `--json`, `--output`, `--verbose`).

---

## `account add <alias>`

Register a new account with an alias. This does **not** authenticate — it only stores the configuration. Run `auth login --account <alias>` afterwards to authenticate.

```bash
# Personal Microsoft account
outlook-cli account add personal --client-id YOUR_CLIENT_ID

# Work/school account with specific tenant
outlook-cli account add work --client-id YOUR_CLIENT_ID --tenant contoso.onmicrosoft.com
```

| Option | Description | Default |
|---|---|---|
| `--client-id <id>` | Azure app registration client ID. One app registration can serve multiple accounts — each user authenticates independently. | Required |
| `--tenant <id>` | Azure AD / Entra ID tenant. Use `common` for personal accounts. For work/school, use the tenant domain or GUID. | `common` |

**Arguments:**
- `<alias>` — A short name for the account (e.g., `personal`, `work`, `team`). Used with `--account` on all commands. Must be unique.

**After adding:** Run `outlook-cli auth login --account <alias>` to authenticate.

### One App Registration, Multiple Accounts

You can use the same Azure app registration (client ID) for multiple accounts. Each user authenticates with their own Microsoft credentials and gets separate tokens:

```bash
outlook-cli account add personal --client-id abc123
outlook-cli account add work --client-id abc123 --tenant contoso.onmicrosoft.com
outlook-cli auth login --account personal    # Signs in as john@outlook.com
outlook-cli auth login --account work        # Signs in as john@contoso.com
```

---

## `account remove <alias>`

Remove an account and delete its cached tokens. This deletes the encrypted cache file (`~/.outlook-cli/cache-{alias}.enc`).

```bash
outlook-cli account remove work
```

**Arguments:**
- `<alias>` — The account alias to remove. Must match an existing account.

The account is removed from `~/.outlook-cli/accounts.json` and its token cache is deleted. If this was the default account, no default is set — you'll need to set a new one with `account set-default`.

---

## `account list`

List all configured accounts with their email addresses and default status.

```bash
outlook-cli account list
outlook-cli account list --json
```

**Example output (text):**
```
  personal  (default)  john@outlook.com
  work                 john@contoso.com
  team                 (not authenticated)
```

The `(default)` marker indicates which account is used when you don't pass `--account`. Accounts that haven't been authenticated yet show `(not authenticated)` instead of an email address.

**Example output (JSON):**
```json
[
  {
    "alias": "personal",
    "email": "john@outlook.com",
    "clientId": "abc123...",
    "tenant": "common",
    "isDefault": true
  },
  {
    "alias": "work",
    "email": "john@contoso.com",
    "clientId": "abc123...",
    "tenant": "contoso.onmicrosoft.com",
    "isDefault": false
  }
]
```

---

## `account set-default <alias>`

Set which account is used by default when `--account` is not specified.

```bash
outlook-cli account set-default work
```

**Arguments:**
- `<alias>` — The account alias to make default. Must match an existing account.

After this, all commands without `--account` will use the `work` account:
```bash
outlook-cli mail inbox            # Uses 'work' account
outlook-cli mail inbox --account personal  # Overrides to 'personal'
```

---

## Account Configuration File

Account configuration is stored in `~/.outlook-cli/accounts.json`. You can edit this file directly for advanced configuration (permissions, parent chains, send_to whitelists), but for basic account management, use the CLI commands.

```json
{
  "accounts": {
    "personal": {
      "clientId": "abc123...",
      "tenant": "common",
      "email": "john@outlook.com"
    },
    "work": {
      "clientId": "abc123...",
      "tenant": "contoso.onmicrosoft.com",
      "email": "john@contoso.com"
    }
  },
  "default": "personal"
}
```

For advanced features like permission restrictions, parent chains, and send_to whitelists, see [MULTI-ACCOUNT.md](../MULTI-ACCOUNT.md) and [SECURITY.md](../SECURITY.md).
