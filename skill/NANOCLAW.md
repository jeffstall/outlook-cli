# NanoClaw Integration — outlook-cli

## Overview

`outlook-cli` integrates with NanoClaw by running as a standard CLI tool inside agent containers. The Claude agent invokes `outlook-cli` commands directly.

## Installation in NanoClaw

### Option 1: Install globally in the container

Add to your container setup or `setupCommand`:

```bash
# From source (recommended during development)
git clone https://github.com/jeffstall/outlook-cli.git /opt/outlook-cli
cd /opt/outlook-cli && npm install && npm link

# Or when published to npm:
# npm install -g outlook-cli
```

### Option 2: Mount from host

Mount the outlook-cli installation directory into the container:

```yaml
# In your NanoClaw container config
volumes:
  - /path/to/outlook-cli:/opt/outlook-cli
```

And add to PATH: `export PATH="/opt/outlook-cli/bin:$PATH"`

## Token Persistence

The token cache lives in `~/.outlook-cli/`. To persist tokens across container restarts, mount this directory:

```yaml
volumes:
  - ~/.outlook-cli:/root/.outlook-cli
```

### Security Note

Mounting `~/.outlook-cli` gives the container access to your encrypted token cache. The cache is encrypted with AES-256-GCM, but the machine-derived passphrase may differ inside the container. Set `OUTLOOK_CLI_PASSPHRASE` explicitly:

```bash
# In your .env or container environment
OUTLOOK_CLI_PASSPHRASE=your-secure-passphrase
```

## Initial Authentication

Since NanoClaw containers may not have a browser, use device code flow:

```bash
# Run inside the container (or on host with the same config)
outlook-cli auth login --device-code --client-id YOUR_CLIENT_ID
```

This displays a code. Go to [https://microsoft.com/devicelogin](https://microsoft.com/devicelogin) on any device, enter the code, and authenticate.

## CLAUDE.md Integration

Add to your group's `CLAUDE.md`:

```markdown
## Outlook Access

You have access to `outlook-cli` for reading and managing Outlook email and calendar.

Key commands:
- `outlook-cli mail inbox --json` — List inbox messages
- `outlook-cli mail read MESSAGE_ID --json --plain` — Read a message
- `outlook-cli mail search "query" --json` — Search messages
- `outlook-cli mail draft --to "addr" --subject "subj" --body "text" --yes --json` — Create draft
- `outlook-cli calendar today --json` — Today's events
- `outlook-cli contacts search "name" --json` — Search contacts

Always use `--json` for structured output. Use `--yes` to skip confirmation prompts.
Cannot send email — only create drafts.
```

## Example: Agent Email Workflow

```
User: "Check my inbox and summarize the latest 5 emails"

Agent runs: outlook-cli mail inbox --top 5 --json
Agent parses JSON, summarizes each message

User: "Draft a reply to the one from Bob"

Agent runs: outlook-cli mail reply MESSAGE_ID --body "Thanks Bob, I'll review this." --yes --json
Agent confirms: "I've created a reply draft. Open Outlook to review and send it."
```

## Environment Variables

| Variable | Purpose | Required |
|---|---|---|
| `OUTLOOK_CLI_CLIENT_ID` | Azure app client ID | Yes (or configure via `account add`) |
| `OUTLOOK_CLI_PASSPHRASE` | Token cache encryption passphrase | Recommended in containers |
| `OUTLOOK_CLI_TENANT_ID` | Azure tenant (default: "common") | No |

## OneCLI Agent Vault Integration

If using NanoClaw's credential proxy (OneCLI Agent Vault), configure it to inject `OUTLOOK_CLI_CLIENT_ID` and `OUTLOOK_CLI_PASSPHRASE` at request time. This keeps credentials out of the container filesystem.
