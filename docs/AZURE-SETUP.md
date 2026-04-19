# Microsoft Entra ID App Registration — Setup Guide

This guide walks you through registering an application in **Microsoft Entra ID** (formerly Azure Active Directory) for `outlook-cli`. The app registration is **free** and lets the CLI authenticate with Microsoft accounts.

> **Enterprise alternative:** If your organization blocks Azure App Registrations or Microsoft Graph API access, you can use the **COM Bridge** instead — it connects directly to Outlook Desktop without needing Azure setup. See [self-hosting.md](self-hosting.md#18-enterprise-com-bridge-deployment) for bridge deployment instructions.

## Prerequisites

- A Microsoft account (personal, work, or school)
- Access to [Microsoft Entra admin center](https://entra.microsoft.com) (free — no subscription required)

## Step 1: Go to App Registrations

1. Open [https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade](https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade)
2. Sign in with your Microsoft account
3. You should see **App registrations** under **Microsoft Entra ID**
4. Alternatively: [portal.azure.com](https://portal.azure.com) → search for **"App registrations"**

## Step 2: Register a New Application

1. Click **"+ New registration"** at the top
2. Fill in the form:
   - **Name:** `outlook-cli` (or any name you like)
   - **Supported account types:** Choose based on your needs:
     - **Accounts in any organizational directory and personal Microsoft accounts** — supports both work/school and personal Outlook.com accounts **(recommended)**
     - **Personal Microsoft accounts only** — for Outlook.com accounts only
     - **Single tenant** — if you only need one organization
   - **Redirect URI:**
     - Platform: **"Mobile and desktop applications"** (NOT Web!)
     - URI: leave blank for now (we'll add it next)
3. Click **"Register"**

> **Note:** The CLI auto-detects the correct authority endpoint (`/common`, `/consumers`, or `/organizations`) based on your App Registration's account type configuration. If you chose "Personal accounts only", the CLI will automatically use the `/consumers` endpoint.

## Step 3: Note Your Client ID

After registration, you'll see the **Overview** page. Copy and save:

- **Application (client) ID** — this is your `OUTLOOK_CLI_CLIENT_ID`
- **Directory (tenant) ID** — this is your `OUTLOOK_CLI_TENANT_ID`

## Step 4: Add Redirect URI

1. Go to **"Authentication"** in the left sidebar
2. Click **"+ Add a platform"**
3. Select **"Mobile and desktop applications"**
4. Under **Custom redirect URIs**, add: `http://localhost:53847/callback`
5. Click **"Configure"**
6. Scroll down to **"Advanced settings"**
7. Set **"Allow public client flows"** to **Yes**
8. Click **"Save"** at the top

## Step 5: Configure API Permissions

1. Go to **"API permissions"** in the left sidebar
2. Click **"+ Add a permission"**
3. Select **"Microsoft Graph"**
4. Select **"Delegated permissions"**
5. Add these permissions (search for each):
   - `User.Read` (usually already added)
   - `Mail.Read`
   - `Mail.ReadWrite`
   - `Mail.Read.Shared` (for reading delegate mailboxes)
   - `Mail.ReadWrite.Shared` (for drafts in delegate mailboxes)
   - `Mail.Send.Shared` (for sending on behalf of a delegate)
   - `Calendars.Read`
   - `Calendars.ReadWrite`
   - `Calendars.Read.Shared` (for reading delegate calendars)
   - `offline_access`
6. Click **"Add permissions"**

### ⚠️ CRITICAL: Do NOT add these permissions:
- `Mail.Send` — The entire security model depends on this NOT being present. `Mail.Send.Shared` (delegate send-on-behalf-of) is safe and separate.
- `Mail.ReadWrite.All` — Application-level access, not needed
- `Calendars.ReadWrite.All` — Application-level access, not needed

## Step 6: Configure the CLI

Set the client ID as an environment variable or pass it to the CLI:

```bash
# Option A: Environment variable
export OUTLOOK_CLI_CLIENT_ID=your-client-id-here

# Option B: Pass to CLI directly
outlook-cli auth login --client-id your-client-id-here

# Option C: Add to account
outlook-cli account add personal --client-id your-client-id-here
```

## Step 7: Authenticate

### On a machine with a browser:
```bash
outlook-cli auth login
```
This opens your browser for Microsoft login (handles 2FA automatically).

### On a headless VM (no browser):
```bash
outlook-cli auth login --device-code
```
This shows a code you enter at [https://microsoft.com/devicelogin](https://microsoft.com/devicelogin) on any device.

## Step 8: Verify

```bash
outlook-cli auth status
```

Should show your email and `Authenticated: ✓ yes`.

## Sharing the App Registration

Multiple users can share the same app registration (client ID). Each user authenticates with their own Microsoft account and gets their own tokens. This is safe because:

- The app has no client secret (public client)
- Tokens are scoped to each user's account
- No one can access another user's data with the shared client ID

## Cost

| Component | Cost |
|---|---|
| Azure App Registration | Free (forever) |
| Graph API calls | Free (included with M365/Outlook license) |
| outlook-cli | Free (MIT license) |

## Troubleshooting

### "AADSTS700016: Application not found"
- Verify the client ID matches your app registration
- Check if the app was registered in the correct tenant

### "redirect_uri does not match"
- Ensure `http://localhost:53847/callback` is added as a redirect URI
- Ensure the platform is "Mobile and desktop applications" (not Web)

### "AADSTS65001: consent required"
- The first login may prompt for consent — click "Accept"
- Admin consent may be required for organizational accounts

### "Port 53847 is in use"
- Another application is using the port
- Use `--device-code` as an alternative

### Device code shows "undefined" or "(unknown)" instead of a code
- The App Registration may not be configured correctly
- Verify **"Allow public client flows"** is set to **Yes** (Step 4, item 7)
- Verify the **Supported account types** includes your account type
- For personal Outlook.com accounts, use "Accounts in any organizational directory and personal Microsoft accounts"
- Re-run with `--verbose` for detailed error output

### "invalid_grant" during device code login
- If the device code wasn't displayed (showed "undefined"), the code request failed before you could enter it. Fix the App Registration first (see above).
- If you saw a valid code: the code may have expired (15-minute limit). Try again and enter the code promptly.
- Verify all API permissions from Step 5 are added
