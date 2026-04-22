# Setting Up outlook-cli with NanoClaw

This guide walks you through running outlook-cli inside a NanoClaw container group, authenticating with Microsoft 365, and configuring scheduled tasks like inbox monitoring and daily digests.

---

## 1. Prerequisites

Before you begin, make sure you have:

- **Docker** installed and running — [Get Docker](https://docs.docker.com/get-docker/)
- **NanoClaw CLI** installed — see [NanoClaw docs](https://docs.nanoclaw.dev) for installation
- **An Azure AD app registration** (created in step 4 below, or reuse one from an existing outlook-cli setup)

Verify your tools:

```bash
docker --version       # Docker 20+ recommended
nanoclaw --version     # any recent version
```

---

## 2. Create a NanoClaw Group

A NanoClaw group is an isolated container environment for your agent and its skills.

```bash
nanoclaw group create outlook-agent
```

Switch to the new group:

```bash
nanoclaw group use outlook-agent
```

---

## 3. Configure the Container

### Option A: Use a Dockerfile

Create a `Dockerfile` in your project directory:

```dockerfile
FROM node:20-slim

# Install outlook-cli
RUN npm install -g outlook-cli

# Create config directory
RUN mkdir -p /root/.outlook-cli

# Set passphrase for encrypted token cache persistence
ENV OUTLOOK_CLI_PASSPHRASE=""

WORKDIR /workspace
```

Build and register with NanoClaw:

```bash
docker build -t outlook-agent .
nanoclaw container set --image outlook-agent
```

### Option B: Use nanoclaw.yaml

Create or edit `nanoclaw.yaml` in your group directory:

```yaml
group: outlook-agent

container:
  image: node:20-slim
  setup:
    - npm install -g outlook-cli
    - mkdir -p /root/.outlook-cli
  volumes:
    - ~/.outlook-cli:/root/.outlook-cli
  env:
    OUTLOOK_CLI_PASSPHRASE: "${OUTLOOK_CLI_PASSPHRASE}"

skills:
  - name: outlook
    path: ./skills/outlook
```

> **💡 Token persistence:** Mount `~/.outlook-cli/` as a volume so authentication tokens survive container restarts. Without this, you must re-authenticate every time the container is recreated.

---

## 4. Authentication

Containers typically have no browser, so use the **device-code flow**.

### Option A: Run the setup script

```bash
./skill/nanoclaw/setup.sh --client-id YOUR_CLIENT_ID
```

The script configures the client ID, starts the device-code flow, and stores the token in the container's mounted volume.

### Option B: Manual authentication

1. Set the passphrase for encrypting the token cache:

   ```bash
   export OUTLOOK_CLI_PASSPHRASE="your-secure-passphrase"
   ```

2. Run the device-code login inside the container:

   ```bash
   nanoclaw exec -- outlook-cli auth login \
     --client-id YOUR_CLIENT_ID \
     --device-code
   ```

3. The CLI prints a URL and a one-time code. Open the URL on any device with a browser, enter the code, and sign in with your Microsoft 365 account.

4. Verify:

   ```bash
   nanoclaw exec -- outlook-cli auth status --json
   ```

### Azure AD app registration

If you haven't created an app registration yet:

1. Go to [Azure Portal → App registrations](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade) → **New registration**.
2. Set redirect URI to `http://localhost` (Public client/native).
3. Add delegated permissions: `Mail.Read`, `Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`, `Contacts.Read`.
4. Grant admin consent.

> **⚠️ Security note:** `Mail.ReadWrite.All` is **never allowed** and will be rejected by outlook-cli's token validator.

---

## 5. Add the Skill

### Copy SKILL.md to the container

1. Copy the skill definition into the container's skills directory:

   ```bash
   cp skill/nanoclaw/SKILL.md ~/.nanoclaw/groups/outlook-agent/skills/outlook/
   ```

2. If your setup uses a CLAUDE.md template, add the outlook block:

   ```bash
   cat skill/nanoclaw/CLAUDE.md >> ~/.nanoclaw/groups/outlook-agent/CLAUDE.md
   ```

### Verify the skill is registered

```bash
nanoclaw skills list
```

You should see `outlook` in the output.

---

## 6. Configure Scheduled Tasks

NanoClaw supports cron-style scheduled tasks. Add these to your `nanoclaw.yaml`:

### Inbox monitoring (every 5 minutes)

```yaml
tasks:
  - name: inbox-monitor
    schedule: "*/5 * * * *"
    command: outlook-cli watch --once --jsonl
    description: Check for new emails every 5 minutes
```

### Daily digest (9:00 AM weekdays)

```yaml
  - name: daily-digest
    schedule: "0 9 * * 1-5"
    command: outlook-cli mail list --top 20 --format json
    description: Morning email summary
```

### Calendar reminder (every 15 minutes during work hours)

```yaml
  - name: calendar-check
    schedule: "*/15 8-18 * * 1-5"
    command: outlook-cli calendar list --today --format json
    description: Check upcoming meetings
```

### Apply the configuration

```bash
nanoclaw tasks sync
```

### Verify scheduled tasks

```bash
nanoclaw tasks list
```

---

## 7. Start the Gateway Channel

Configure the outlook gateway channel in your `nanoclaw.yaml`:

```yaml
channels:
  - name: outlook
    type: process
    command: outlook-cli watch --mode webhook --jsonl
    format: jsonl
    restart: always
```

Start the channel:

```bash
nanoclaw channels start outlook
```

Verify the channel is running:

```bash
nanoclaw channels status
```

---

## 8. Verify

Test the full pipeline by running commands inside the container:

1. **List recent emails:**

   ```bash
   nanoclaw exec -- outlook-cli mail list --top 5
   ```

2. **Read a specific message:**

   ```bash
   nanoclaw exec -- outlook-cli mail read MESSAGE_ID
   ```

3. **Check calendar:**

   ```bash
   nanoclaw exec -- outlook-cli calendar list --today
   ```

4. **Test the agent skill** (if your agent is running):

   ```
   Read my latest 5 emails
   ```

If all commands succeed, your NanoClaw setup is complete.

---

## 9. Troubleshooting

| Problem | Solution |
|---|---|
| **"Token expired" inside container** | Re-run `nanoclaw exec -- outlook-cli auth login --client-id YOUR_CLIENT_ID --device-code`. Make sure `OUTLOOK_CLI_PASSPHRASE` is set and the volume is mounted. |
| **Tokens lost after container restart** | Mount `~/.outlook-cli/` as a volume (see step 3). Without the volume mount, the encrypted token cache is lost when the container is recreated. |
| **"Permission denied" on volume mount** | Check ownership: `ls -la ~/.outlook-cli/`. Fix with `chmod 700 ~/.outlook-cli/` and ensure the container user matches the file owner. On Linux, you may need `--user $(id -u):$(id -g)` in Docker. |
| **"outlook-cli not found" in container** | Verify the install: `nanoclaw exec -- which outlook-cli`. If missing, rebuild the container image or re-run `npm install -g outlook-cli` inside it. |
| **Scheduled tasks not running** | Run `nanoclaw tasks list` to check status. Verify the container is running with `nanoclaw group status`. |
| **"OUTLOOK_CLI_PASSPHRASE not set"** | Set it in `nanoclaw.yaml` under `container.env` or export it before starting the group: `export OUTLOOK_CLI_PASSPHRASE="your-passphrase"`. |

### Run a health check

```bash
nanoclaw exec -- outlook-cli doctor
```

### View container logs

```bash
nanoclaw logs outlook-agent --tail 50
```

### Enable verbose logging

```yaml
# In nanoclaw.yaml
container:
  env:
    OUTLOOK_CLI_LOG_LEVEL: debug
```

Then restart the group:

```bash
nanoclaw group restart outlook-agent
```
