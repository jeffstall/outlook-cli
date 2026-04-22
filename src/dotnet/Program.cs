/// <summary>
/// Main entry point — central wiring of all subcommands and global options.
///
/// Uses System.CommandLine (2.0.5 stable) to build the CLI tree.
///
/// Global options defined here are available to every subcommand:
///   --account  — selects which authenticated account to use
///   --as       — delegate access (Graph API targets /users/{email})
///   --format   — output format (text, json, markdown, html)
///   --json     — shorthand for --format json
///   --output   — write output to file instead of stdout
///   --verbose  — verbose logging
///
/// Command structure matches the Node.js implementation:
///   auth    → login, logout, status
///   account → add, remove, list, set-default
///   mail    → inbox, read, search, folders, draft, reply, forward, move, flag, mark-read, send
///   calendar→ today, week, range, view, list-calendars, create
///   contacts→ search, alias (set, remove, list)
/// </summary>

using System.CommandLine;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization.Metadata;
using Microsoft.Identity.Client;
using Microsoft.M365Tool.Cli;
using Microsoft.M365Tool.Cli.Accounts;
using Microsoft.M365Tool.Cli.Auth;
using Microsoft.M365Tool.Cli.Contacts;
using Microsoft.M365Tool.Cli.Database;
using Microsoft.M365Tool.Common.Errors;
using Microsoft.M365Tool.Cli.Graph;
using Microsoft.M365Tool.Cli.Output;
using Microsoft.M365Tool.Cli.Providers;
using Microsoft.M365Tool.Common.Security;
using Microsoft.M365Tool.Cli.Security;
using Microsoft.M365Tool.Cli.Watch;

// ── Version stamp (staleness detection) ────────────────
VersionInfo.StampVersion();

// ── Global options ──────────────────────────────────────
var accountOption = new Option<string?>("--account", "-a") { Description = "Use specific account (default: default account)" };
var asOption = new Option<string?>("--as") { Description = "Access another user's mailbox as delegate" };
var formatOption = new Option<string?>("--format") { Description = "Output format: text, json, markdown, html (default: text)" };
var jsonOption = new Option<bool>("--json") { Description = "Shorthand for --format json" };
var outputOption = new Option<string?>("--output") { Description = "Write output to file instead of stdout" };
var verboseOption = new Option<bool>("--verbose") { Description = "Verbose logging" };

var rootCommand = new RootCommand("Cross-platform CLI for Microsoft Outlook via Graph API");
accountOption.Recursive = true;
rootCommand.Options.Add(accountOption);
asOption.Recursive = true;
rootCommand.Options.Add(asOption);
formatOption.Recursive = true;
rootCommand.Options.Add(formatOption);
jsonOption.Recursive = true;
rootCommand.Options.Add(jsonOption);
outputOption.Recursive = true;
rootCommand.Options.Add(outputOption);
verboseOption.Recursive = true;
rootCommand.Options.Add(verboseOption);

// ── Helper functions ────────────────────────────────────

/// <summary>Build a Graph client from the global options, resolving account and delegate. Returns client, account email, and alias.</summary>
static (GraphClient Client, string? AccountEmail, string Alias) BuildClientWithEmail(string? accountAlias, string? asEmail)
{
    var delegateFor = !string.IsNullOrEmpty(asEmail) ? AliasManager.ResolveAlias(asEmail) : null;
    var (account, alias) = AccountManager.ResolveAccount(accountAlias);
    var client = GraphClient.CreateGraphClient(alias, account, delegateFor);
    return (client, account.Email, alias);
}

/// <summary>Build a Graph client from the global options, resolving account and delegate.</summary>
static GraphClient BuildClient(string? accountAlias, string? asEmail)
{
    return BuildClientWithEmail(accountAlias, asEmail).Client;
}

/// <summary>
/// Assert that the resolved account is allowed to perform write operations.
/// Read-only accounts cannot send, draft, move, delete, flag, mark-read, etc.
/// </summary>
static void AssertWriteAllowed(string? accountAlias, string operation)
{
    var (account, resolvedAlias) = AccountManager.ResolveAccount(accountAlias);
    if (account.IsReadOnly)
    {
        Console.Error.WriteLine($"✗ Account \"{resolvedAlias}\" is read-only. Cannot {operation}.");
        Console.Error.WriteLine($"  To change this, run: outlook-cli account set {resolvedAlias} --mode full");
        Environment.ExitCode = 1;
        throw new InvalidOperationException($"Account \"{resolvedAlias}\" is read-only.");
    }
}

/// <summary>
/// Build a provider-agnostic mail provider for the given account.
///
/// WHY THIS EXISTS (in addition to BuildClient):
///   BuildClient always returns a GraphClient. BuildMailProvider returns an IMailProvider
///   which could be backed by Graph API or COM Bridge depending on account.Provider.
///   Command handlers can use either — BuildClient for Graph-specific operations (drive, watch),
///   BuildMailProvider for mail operations that should work with any backend.
///
/// MIGRATION PLAN:
///   Today all command handlers use BuildClient + static service methods.
///   When the bridge provider is implemented, handlers will migrate to BuildMailProvider
///   so they work with both Graph and Bridge accounts. The migration is one handler at a time,
///   tested individually — no big-bang refactor needed.
/// </summary>
static IMailProvider BuildMailProvider(string? accountAlias, string? asEmail)
{
    var (account, alias) = AccountManager.ResolveAccount(accountAlias);

    // Bridge provider talks directly to the bridge HTTP server — no GraphClient needed.
    // Creating a GraphClient would fail because bridge accounts have no Azure AD client ID.
    if (account.Provider == "bridge")
        return ProviderFactory.CreateMailProvider(account);
    var delegateFor = !string.IsNullOrEmpty(asEmail) ? AliasManager.ResolveAlias(asEmail) : null;
    var client = GraphClient.CreateGraphClient(alias, account, delegateFor);
    return ProviderFactory.CreateMailProvider(account, client);
}

static ICalendarProvider BuildCalendarProvider(string? accountAlias, string? asEmail)
{
    var (account, alias) = AccountManager.ResolveAccount(accountAlias);
    if (account.Provider == "bridge")
        return ProviderFactory.CreateCalendarProvider(account);
    var delegateFor = !string.IsNullOrEmpty(asEmail) ? AliasManager.ResolveAlias(asEmail) : null;
    var client = GraphClient.CreateGraphClient(alias, account, delegateFor);
    return ProviderFactory.CreateCalendarProvider(account, client);
}

static IContactsProvider BuildContactsProvider(string? accountAlias, string? asEmail)
{
    var (account, alias) = AccountManager.ResolveAccount(accountAlias);
    if (account.Provider == "bridge")
        return ProviderFactory.CreateContactsProvider(account);
    var delegateFor = !string.IsNullOrEmpty(asEmail) ? AliasManager.ResolveAlias(asEmail) : null;
    var client = GraphClient.CreateGraphClient(alias, account, delegateFor);
    return ProviderFactory.CreateContactsProvider(account, client);
}

/// <summary>Render and output a JsonElement using the formatter.</summary>
static async Task RenderOutput(JsonElement? data, string entityType, string? format, bool json, string? outputFile, string? extra = null)
{
    if (data == null || !data.HasValue) return;
    await OutputFormatter.OutputAsync(data.Value, entityType, format, json, outputFile, extra);
}

/// <summary>Serialize a typed object to JsonElement for output using source-generated context.</summary>
static JsonElement ToJsonElement<T>(T obj, JsonTypeInfo<T> typeInfo)
{
    var json = JsonSerializer.Serialize(obj, typeInfo);
    return JsonDocument.Parse(json).RootElement.Clone();
}

/// <summary>Convert a JsonNode to a JsonElement for output.</summary>
static JsonElement NodeToElement(JsonNode obj)
{
    return JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
}

/// <summary>Format byte count as human-readable file size (e.g., "2.4 MB").</summary>
static string FormatFileSize(long bytes)
{
    if (bytes < 1024) return $"{bytes} B";
    if (bytes < 1024 * 1024) return $"{bytes / 1024.0:F1} KB";
    if (bytes < 1024L * 1024 * 1024) return $"{bytes / (1024.0 * 1024):F1} MB";
    return $"{bytes / (1024.0 * 1024 * 1024):F1} GB";
}

// ════════════════════════════════════════════════════════
//  AUTH COMMANDS
// ════════════════════════════════════════════════════════

var authCommand = new Command("auth", "Authentication management");

// auth login
var loginCommand = new Command("login", "Authenticate with Microsoft (default account)");
var deviceCodeOption = new Option<bool>("--device-code") { Description = "Use device code flow (for headless environments)" };
var loginTenantOption = new Option<string?>("--tenant") { Description = "Azure AD tenant ID (default: \"common\")" };
var loginClientIdOption = new Option<string?>("--client-id") { Description = "Azure app client ID" };
loginCommand.Options.Add(deviceCodeOption);
loginCommand.Options.Add(loginTenantOption);
loginCommand.Options.Add(loginClientIdOption);

loginCommand.SetAction(async (parseResult) =>
{
    var accountAlias = parseResult.GetValue(accountOption);
    var verbose = parseResult.GetValue(verboseOption);
    var isJson = parseResult.GetValue(jsonOption);
    var useDeviceCode = parseResult.GetValue(deviceCodeOption);
    var tenantOpt = parseResult.GetValue(loginTenantOption);
    var clientIdOpt = parseResult.GetValue(loginClientIdOption);

    var manager = AccountManager.Instance;
    var alias = accountAlias ?? manager.GetDefaultAlias() ?? "default";

    try
    {
        var account = manager.GetAccount(alias);
        var tenantId = tenantOpt ?? account?.TenantId ?? "common";
        var clientId = clientIdOpt ?? account?.ClientId ?? Environment.GetEnvironmentVariable("OUTLOOK_CLI_CLIENT_ID");

        if (string.IsNullOrEmpty(clientId))
        {
            Console.Error.WriteLine("Error: No client ID configured.");
            Console.Error.WriteLine("Provide --client-id, set OUTLOOK_CLI_CLIENT_ID env var, or add an account first.");
            Environment.ExitCode = 1;
            return;
        }

        var msalClient = MsalClientFactory.CreateMsalClient(alias, clientId, tenantId);
        var loginScopes = MsalClientFactory.GetScopesForAccount(account);
        AuthenticationResult result;

        if (useDeviceCode)
        {
            try
            {
                result = await AuthFlows.DeviceCodeLoginAsync(msalClient, verbose, loginScopes);
            }
            catch (AuthorityMismatchException retryEx)
            {
                // Auto-correct authority if pre-flight detected a mismatch
                tenantId = retryEx.CorrectTenant;
                msalClient = MsalClientFactory.CreateMsalClient(alias, clientId, tenantId);
                result = await AuthFlows.DeviceCodeLoginAsync(msalClient, verbose, loginScopes);
            }
        }
        else
        {
            result = await AuthFlows.InteractiveLoginAsync(msalClient, loginScopes);
        }

        // Validate token doesn't have Mail.Send
        TokenValidator.ValidateTokenScopes(result);

        // Save/update account
        manager.AddAccount(alias,
            clientId: clientId,
            tenantId: tenantId,
            email: result.Account?.Username ?? "unknown",
            homeAccountId: result.Account?.HomeAccountId?.Identifier);

        if (isJson)
        {
            Console.WriteLine(JsonSerializer.Serialize(
                new SuccessResponse(true, Account: alias, Email: result.Account?.Username),
                OutlookCliJsonContext.Default.SuccessResponse));
        }
        else
        {
            Console.WriteLine($"✓ Logged in as {result.Account?.Username ?? "unknown"} (account: {alias})");
        }
    }
    catch (Exception ex)
    {
        var msg = ex.Message;
        if (msg.Contains("invalid_grant"))
        {
            Console.Error.WriteLine("Login failed: The device code expired or was already used.");
            Console.Error.WriteLine("Please try again — you have ~15 minutes to enter the code after it appears.");
        }
        else if (msg.Contains("authorization_pending"))
        {
            Console.Error.WriteLine("Login timed out waiting for you to enter the code.");
        }
        else if (msg.Contains("AADSTS700016") || msg.Contains("not found in the directory"))
        {
            Console.Error.WriteLine("Login failed: The client ID was not found in Microsoft Entra ID.");
            Console.Error.WriteLine("Verify your --client-id matches the Application (client) ID in your App Registration.");
        }
        else if (msg.Contains("AADSTS65001") || msg.Contains("consent"))
        {
            Console.Error.WriteLine("Login failed: Admin consent may be required for the requested permissions.");
        }
        else
        {
            Console.Error.WriteLine($"Login failed: {msg}");
        }

        if (verbose) Console.Error.WriteLine(ex.ToString());
        Environment.ExitCode = 1;
    }
});
authCommand.Subcommands.Add(loginCommand);

// auth logout
var logoutCommand = new Command("logout", "Clear cached tokens for the current account");
logoutCommand.SetAction(async (parseResult) =>
{
    var accountAlias = parseResult.GetValue(accountOption);
    var isJson = parseResult.GetValue(jsonOption);

    var manager = AccountManager.Instance;
    var alias = accountAlias ?? manager.GetDefaultAlias() ?? "default";

    try
    {
        var account = manager.GetAccount(alias);
        if (account == null)
        {
            Console.Error.WriteLine($"No account found with alias: {alias}");
            Environment.ExitCode = 1;
            return;
        }

        var msalClient = MsalClientFactory.CreateMsalClient(alias, account.ClientId, account.TenantId);
        var cache = msalClient.GetAccountsAsync();
        var accounts = await cache;

        foreach (var acct in accounts)
        {
            await msalClient.RemoveAsync(acct);
        }

        if (isJson)
        {
            Console.WriteLine(JsonSerializer.Serialize(
                new SuccessResponse(true, Account: alias),
                OutlookCliJsonContext.Default.SuccessResponse));
        }
        else
        {
            Console.WriteLine($"✓ Logged out of account: {alias}");
        }
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"Logout failed: {ex.Message}");
        Environment.ExitCode = 1;
    }
});
authCommand.Subcommands.Add(logoutCommand);

// auth status
var statusCommand = new Command("status", "Show authentication status");
statusCommand.SetAction(async (parseResult) =>
{
    var accountAlias = parseResult.GetValue(accountOption);
    var isJson = parseResult.GetValue(jsonOption);

    var manager = AccountManager.Instance;
    var alias = accountAlias ?? manager.GetDefaultAlias() ?? "default";

    try
    {
        var account = manager.GetAccount(alias);
        if (account == null)
        {
            if (isJson)
            {
                Console.WriteLine(JsonSerializer.Serialize(
                    new AuthStatusResponse(false, Account: alias),
                    OutlookCliJsonContext.Default.AuthStatusResponse));
            }
            else
            {
                Console.WriteLine($"Account \"{alias}\" not configured.");
            }
            return;
        }

        var msalClient = MsalClientFactory.CreateMsalClient(alias, account.ClientId, account.TenantId);
        var accounts = await msalClient.GetAccountsAsync();
        var hasAccounts = accounts.Any();

        if (isJson)
        {
            Console.WriteLine(new JsonObject
            {
                ["account"] = alias,
                ["email"] = account.Email,
                ["authenticated"] = hasAccounts,
                ["tenantId"] = account.TenantId
            }.ToJsonString(OutlookCliJsonContext.Default.Options));
        }
        else
        {
            Console.WriteLine($"Account:       {alias}");
            Console.WriteLine($"Email:         {account.Email}");
            Console.WriteLine($"Authenticated: {(hasAccounts ? "✓ yes" : "✗ no")}");
            Console.WriteLine($"Tenant:        {account.TenantId}");
        }
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"Status check failed: {ex.Message}");
        Environment.ExitCode = 1;
    }
});
authCommand.Subcommands.Add(statusCommand);
rootCommand.Subcommands.Add(authCommand);

// ════════════════════════════════════════════════════════
//  ACCOUNT COMMANDS
// ════════════════════════════════════════════════════════

var accountCommand = new Command("account", "Multi-account management");

// account add
var addAliasArg = new Argument<string>("alias") { Description = "Account alias name" };
var addCommand = new Command("add", "Add a new account");
var addClientIdOption = new Option<string?>("--client-id") { Description = "Azure app client ID" };
var addTenantOption = new Option<string?>("--tenant") { Description = "Azure AD tenant ID (default: \"common\")" };
var addReadOnlyOption = new Option<bool>("--read-only") { Description = "Restrict to read-only mode (no send, draft, move, delete)" };
var addScopesOption = new Option<string?>("--scopes") { Description = "Custom MSAL scopes (comma-separated, advanced)" };
var addProviderOption = new Option<string?>("--provider") { Description = "Backend provider: \"graph\" (default) or \"bridge\"" };
var addBridgeUrlOption = new Option<string?>("--bridge-url") { Description = "COM Bridge server URL (only for provider: bridge)" };
var addBridgeSecretOption = new Option<string?>("--bridge-secret") { Description = "Shared secret for bridge authentication" };
var addBridgeAccountOption = new Option<string?>("--bridge-account") { Description = "Bridge account name for multi-store routing (maps to accounts in bridge.json)" };
addCommand.Arguments.Add(addAliasArg);
addCommand.Options.Add(addClientIdOption);
addCommand.Options.Add(addTenantOption);
addCommand.Options.Add(addReadOnlyOption);
addCommand.Options.Add(addScopesOption);
addCommand.Options.Add(addProviderOption);
addCommand.Options.Add(addBridgeUrlOption);
addCommand.Options.Add(addBridgeSecretOption);
addCommand.Options.Add(addBridgeAccountOption);

addCommand.SetAction((parseResult) =>
{
    var alias = parseResult.GetValue(addAliasArg);
    var isJson = parseResult.GetValue(jsonOption);
    var clientIdVal = parseResult.GetValue(addClientIdOption)
        ?? Environment.GetEnvironmentVariable("OUTLOOK_CLI_CLIENT_ID");
    var tenantVal = parseResult.GetValue(addTenantOption) ?? "common";
    var readOnly = parseResult.GetValue(addReadOnlyOption);
    var scopesVal = parseResult.GetValue(addScopesOption);
    var providerVal = parseResult.GetValue(addProviderOption);
    var bridgeUrlVal = parseResult.GetValue(addBridgeUrlOption);
    var bridgeSecretVal = parseResult.GetValue(addBridgeSecretOption);
    var bridgeAccountVal = parseResult.GetValue(addBridgeAccountOption);

    if (string.IsNullOrEmpty(alias))
    {
        Console.Error.WriteLine("Error: Account alias is required.");
        Environment.ExitCode = 1;
        return;
    }

    var isBridge = string.Equals(providerVal, "bridge", StringComparison.OrdinalIgnoreCase);

    // Validate provider value if specified
    if (!string.IsNullOrEmpty(providerVal) && !isBridge
        && !string.Equals(providerVal, "graph", StringComparison.OrdinalIgnoreCase))
    {
        Console.Error.WriteLine($"Error: Unknown provider \"{providerVal}\". Valid providers: \"graph\", \"bridge\".");
        Environment.ExitCode = 1;
        return;
    }

    // Bridge provider requires a bridge URL but not a client ID.
    // Graph provider requires a client ID but not a bridge URL.
    if (isBridge)
    {
        if (string.IsNullOrEmpty(bridgeUrlVal))
        {
            Console.Error.WriteLine("Error: --bridge-url is required when --provider is \"bridge\".");
            Environment.ExitCode = 1;
            return;
        }
    }
    else
    {
        // Reject bridge-specific options when using graph provider
        if (!string.IsNullOrEmpty(bridgeUrlVal) || !string.IsNullOrEmpty(bridgeSecretVal))
        {
            Console.Error.WriteLine("Error: --bridge-url and --bridge-secret are only valid with --provider bridge.");
            Environment.ExitCode = 1;
            return;
        }

        if (string.IsNullOrEmpty(clientIdVal))
        {
            Console.Error.WriteLine("Error: --client-id is required (or set OUTLOOK_CLI_CLIENT_ID env var)");
            Environment.ExitCode = 1;
            return;
        }
    }

    var manager = AccountManager.Instance;
    var mode = readOnly ? "read-only" : "full";
    List<string>? customScopes = null;
    if (!string.IsNullOrEmpty(scopesVal))
    {
        customScopes = scopesVal.Split(',').Select(s => s.Trim()).Where(s => s.Length > 0).ToList();
    }

    // WHY null for bridge: bridge accounts discover email from the health endpoint.
    // Setting a placeholder like "(not yet authenticated)" would display incorrectly.
    var emailVal = isBridge ? null : "(not yet authenticated)";
    manager.AddAccount(alias, clientIdVal ?? "", tenantVal, email: emailVal,
        mode: mode, scopes: customScopes,
        provider: providerVal, bridgeUrl: bridgeUrlVal, bridgeSecret: bridgeSecretVal,
        bridgeAccount: bridgeAccountVal);

    var modeLabel = readOnly ? " (read-only)" : "";
    if (isJson)
    {
        var result = new JsonObject
        {
            ["success"] = true,
            ["alias"] = alias,
            ["clientId"] = clientIdVal ?? "",
            ["tenantId"] = tenantVal,
            ["mode"] = mode,
            ["provider"] = providerVal ?? "graph"
        };
        Console.WriteLine(result.ToJsonString(OutlookCliJsonContext.Default.Options));
    }
    else
    {
        if (isBridge)
        {
            // Bridge accounts authenticate through the bridge server, not Azure AD
            Console.WriteLine($"✓ Account \"{alias}\" added{modeLabel} (provider: bridge → {bridgeUrlVal}).");
        }
        else
        {
            Console.WriteLine($"✓ Account \"{alias}\" added{modeLabel}. Run `outlook-cli auth login --account {alias}` to authenticate.");
        }
    }
});
accountCommand.Subcommands.Add(addCommand);

// account remove
var removeAliasArg = new Argument<string>("alias") { Description = "Account alias to remove" };
var removeCommand = new Command("remove", "Remove an account");
removeCommand.Arguments.Add(removeAliasArg);
removeCommand.SetAction((parseResult) =>
{
    var alias = parseResult.GetValue(removeAliasArg);
    var isJson = parseResult.GetValue(jsonOption);
    var manager = AccountManager.Instance;

    if (string.IsNullOrEmpty(alias))
    {
        Console.Error.WriteLine("Error: Account alias is required.");
        Environment.ExitCode = 1;
        return;
    }

    if (manager.GetAccount(alias) == null)
    {
        Console.Error.WriteLine($"Account \"{alias}\" not found.");
        Environment.ExitCode = 1;
        return;
    }

    manager.RemoveAccount(alias);

    if (isJson)
    {
        Console.WriteLine(new JsonObject
        {
            ["success"] = true,
            ["removed"] = alias
        }.ToJsonString(OutlookCliJsonContext.Default.Options));
    }
    else
    {
        Console.WriteLine($"✓ Account \"{alias}\" removed.");
    }
});
accountCommand.Subcommands.Add(removeCommand);

// account rename
var renameOldArg = new Argument<string>("old-alias") { Description = "Current account alias" };
var renameNewArg = new Argument<string>("new-alias") { Description = "New account alias" };
var renameCommand = new Command("rename", "Rename an account alias");
renameCommand.Arguments.Add(renameOldArg);
renameCommand.Arguments.Add(renameNewArg);
renameCommand.SetAction((parseResult) =>
{
    var oldAlias = parseResult.GetValue(renameOldArg);
    var newAlias = parseResult.GetValue(renameNewArg);
    var isJson = parseResult.GetValue(jsonOption);
    var manager = AccountManager.Instance;

    if (string.IsNullOrEmpty(oldAlias) || string.IsNullOrEmpty(newAlias))
    {
        Console.Error.WriteLine("Error: Both old and new aliases are required.");
        Environment.ExitCode = 1;
        return;
    }

    if (manager.GetAccount(oldAlias) == null)
    {
        Console.Error.WriteLine($"Account \"{oldAlias}\" not found.");
        Environment.ExitCode = 1;
        return;
    }

    if (manager.GetAccount(newAlias) != null)
    {
        Console.Error.WriteLine($"Account \"{newAlias}\" already exists.");
        Environment.ExitCode = 1;
        return;
    }

    manager.RenameAccount(oldAlias, newAlias);

    if (isJson)
    {
        Console.WriteLine(new JsonObject
        {
            ["success"] = true,
            ["oldAlias"] = oldAlias,
            ["newAlias"] = newAlias
        }.ToJsonString(OutlookCliJsonContext.Default.Options));
    }
    else
    {
        Console.WriteLine($"✓ Account \"{oldAlias}\" renamed to \"{newAlias}\".");
    }
});
accountCommand.Subcommands.Add(renameCommand);

// account list
var listAccountsCommand = new Command("list", "List all accounts");
listAccountsCommand.SetAction(async (parseResult) =>
{
    var isJson = parseResult.GetValue(jsonOption);
    var manager = AccountManager.Instance;
    var accounts = manager.ListAccounts();
    var defaultAlias = manager.GetDefaultAlias();

    if (isJson)
    {
        // WHY dictionary (not array): allows direct access like accounts.test.email
        // without searching through an array. Keyed by alias for easy lookup.
        var acctDict = new JsonObject();
        foreach (var acct in accounts)
            acctDict[acct.Alias] = JsonNode.Parse(JsonSerializer.Serialize(acct, OutlookCliJsonContext.Default.AccountConfig));
        Console.WriteLine(new JsonObject
        {
            ["accounts"] = acctDict,
            ["defaultAccount"] = defaultAlias
        }.ToJsonString(OutlookCliJsonContext.Default.Options));
    }
    else
    {
        if (accounts.Count == 0)
        {
            Console.WriteLine("No accounts configured. Run `outlook-cli account add <alias> --client-id <id>` to add one.");
            return;
        }

        // WHY table format: the old format didn't show bridge account emails or
        // make the provider/health status clear at a glance. A columnar layout
        // lets users quickly see alias, email, and connection status.

        // First pass: resolve bridge health + email so we can compute column widths.
        // WHY first pass: we need to know the max width of each column to align them.
        var rows = new List<(string marker, string alias, string email, string provider)>();
        foreach (var acct in accounts)
        {
            var marker = acct.Alias == defaultAlias ? "*" : " ";
            var modeTag = acct.IsReadOnly ? " [ro]" : "";
            var alias = acct.Alias + modeTag;

            if (string.Equals(acct.Provider, "bridge", StringComparison.OrdinalIgnoreCase))
            {
                var bridgeStatus = "offline";
                string? email = null;
                if (!string.IsNullOrEmpty(acct.BridgeUrl))
                {
                    try
                    {
                        using var httpClient = new HttpClient { Timeout = TimeSpan.FromSeconds(2) };
                        var healthUrl = acct.BridgeUrl.TrimEnd('/') + "/health";
                        var response = await httpClient.GetAsync(healthUrl);
                        if (response.IsSuccessStatusCode)
                        {
                            bridgeStatus = "✓ healthy";

                            // WHY parse health JSON: the bridge returns the Outlook user's email
                            // in the health response so we can display it without separate auth.
                            var json = await response.Content.ReadAsStringAsync();
                            var doc = JsonDocument.Parse(json);
                            if (doc.RootElement.TryGetProperty("email", out var emailProp) && emailProp.ValueKind == JsonValueKind.String)
                                email = emailProp.GetString();

                            // WHY cache email: so it displays correctly even when bridge is offline.
                            // Only update if we got a new, non-empty email from the bridge.
                            if (!string.IsNullOrEmpty(email) && email != acct.Email)
                                manager.UpdateAccountEmail(acct.Alias, email);
                        }
                        else
                        {
                            bridgeStatus = $"error ({(int)response.StatusCode})";
                        }
                    }
                    catch
                    {
                        bridgeStatus = "offline";
                    }
                }

                // WHY fallback chain: live email → cached email → "(bridge)"
                // WHY filter "(not yet authenticated)": legacy bridge accounts stored this
                // placeholder before we started caching real emails from the health endpoint.
                var cachedEmail = acct.Email;
                if (cachedEmail == "(not yet authenticated)") cachedEmail = null;
                var displayEmail = email ?? cachedEmail ?? "(bridge)";
                var accountTag = !string.IsNullOrEmpty(acct.BridgeAccount)
                    ? $" → {acct.BridgeAccount}" : "";

                // WHY show host:port (not full URL): keeps the provider column compact.
                var hostPort = "";
                if (!string.IsNullOrEmpty(acct.BridgeUrl))
                {
                    try { hostPort = new Uri(acct.BridgeUrl).Authority; } catch { hostPort = acct.BridgeUrl; }
                }
                rows.Add((marker, alias, displayEmail, $"bridge: {bridgeStatus} ({hostPort}{accountTag})"));
            }
            else
            {
                var email = acct.Email ?? "(not yet authenticated)";
                rows.Add((marker, alias, email, "M365"));
            }
        }

        // Compute column widths
        var aliasWidth = Math.Max(5, rows.Max(r => r.alias.Length));
        var emailWidth = Math.Max(5, rows.Max(r => r.email.Length));

        // Print table
        Console.WriteLine($"  {"Alias".PadRight(aliasWidth)}   {"Email".PadRight(emailWidth)}   Provider");
        Console.WriteLine($"  {new string('─', aliasWidth)}   {new string('─', emailWidth)}   {new string('─', 40)}");
        foreach (var (marker, alias, email, provider) in rows)
        {
            Console.WriteLine($"{marker} {alias.PadRight(aliasWidth)}   {email.PadRight(emailWidth)}   {provider}");
        }
    }
});
accountCommand.Subcommands.Add(listAccountsCommand);

// account set-default
var setDefaultAliasArg = new Argument<string>("alias") { Description = "Account alias to set as default" };
var setDefaultCommand = new Command("set-default", "Set the default account");
setDefaultCommand.Arguments.Add(setDefaultAliasArg);
setDefaultCommand.SetAction((parseResult) =>
{
    var alias = parseResult.GetValue(setDefaultAliasArg);
    var isJson = parseResult.GetValue(jsonOption);
    var manager = AccountManager.Instance;

    if (string.IsNullOrEmpty(alias))
    {
        Console.Error.WriteLine("Error: Account alias is required.");
        Environment.ExitCode = 1;
        return;
    }

    if (manager.GetAccount(alias) == null)
    {
        Console.Error.WriteLine($"Account \"{alias}\" not found.");
        Environment.ExitCode = 1;
        return;
    }

    manager.SetDefault(alias);

    if (isJson)
    {
        Console.WriteLine(new JsonObject
        {
            ["success"] = true,
            ["defaultAccount"] = alias
        }.ToJsonString(OutlookCliJsonContext.Default.Options));
    }
    else
    {
        Console.WriteLine($"✓ Default account set to \"{alias}\".");
    }
});
accountCommand.Subcommands.Add(setDefaultCommand);

// account set
var setAliasArg = new Argument<string>("alias") { Description = "Account alias to update" };
var setCommand = new Command("set", "Update account settings");
var setReadOnlyOption = new Option<bool>("--read-only") { Description = "Restrict to read-only mode" };
var setModeOption = new Option<string?>("--mode") { Description = "Account mode: \"full\" or \"read-only\"" };
var setScopesOption = new Option<string?>("--scopes") { Description = "Custom MSAL scopes (comma-separated)" };
var setClientIdOption = new Option<string?>("--client-id") { Description = "Change Azure app client ID" };
var setTenantOption = new Option<string?>("--tenant") { Description = "Change Azure AD tenant ID" };
var setProviderOption = new Option<string?>("--provider") { Description = "Backend provider: \"graph\" or \"bridge\"" };
var setBridgeUrlOption = new Option<string?>("--bridge-url") { Description = "COM Bridge server URL" };
var setBridgeSecretOption = new Option<string?>("--bridge-secret") { Description = "Shared secret for bridge authentication" };
var setBridgeAccountOption = new Option<string?>("--bridge-account") { Description = "Bridge account name for multi-store routing" };
setCommand.Arguments.Add(setAliasArg);
setCommand.Options.Add(setReadOnlyOption);
setCommand.Options.Add(setModeOption);
setCommand.Options.Add(setScopesOption);
setCommand.Options.Add(setClientIdOption);
setCommand.Options.Add(setTenantOption);
setCommand.Options.Add(setProviderOption);
setCommand.Options.Add(setBridgeUrlOption);
setCommand.Options.Add(setBridgeSecretOption);
setCommand.Options.Add(setBridgeAccountOption);

setCommand.SetAction((parseResult) =>
{
    var alias = parseResult.GetValue(setAliasArg);
    var isJson = parseResult.GetValue(jsonOption);
    var manager = AccountManager.Instance;

    if (string.IsNullOrEmpty(alias))
    {
        Console.Error.WriteLine("Error: Account alias is required.");
        Environment.ExitCode = 1;
        return;
    }

    var account = manager.GetAccount(alias);

    if (account == null)
    {
        Console.Error.WriteLine($"Account \"{alias}\" not found.");
        Environment.ExitCode = 1;
        return;
    }

    var needsRelogin = false;
    var readOnly = parseResult.GetValue(setReadOnlyOption);
    var modeVal = parseResult.GetValue(setModeOption);
    var scopesVal = parseResult.GetValue(setScopesOption);
    var clientIdVal = parseResult.GetValue(setClientIdOption);
    var tenantVal = parseResult.GetValue(setTenantOption);
    var providerVal = parseResult.GetValue(setProviderOption);
    var bridgeUrlVal = parseResult.GetValue(setBridgeUrlOption);
    var bridgeSecretVal = parseResult.GetValue(setBridgeSecretOption);
    var bridgeAccountVal = parseResult.GetValue(setBridgeAccountOption);

    // Validate provider value if specified
    if (!string.IsNullOrEmpty(providerVal)
        && !string.Equals(providerVal, "graph", StringComparison.OrdinalIgnoreCase)
        && !string.Equals(providerVal, "bridge", StringComparison.OrdinalIgnoreCase))
    {
        Console.Error.WriteLine($"Error: Unknown provider \"{providerVal}\". Valid providers: \"graph\", \"bridge\".");
        Environment.ExitCode = 1;
        return;
    }

    if (readOnly)
    {
        account.Mode = "read-only";
        needsRelogin = true;
    }
    else if (!string.IsNullOrEmpty(modeVal))
    {
        if (modeVal != "full" && modeVal != "read-only")
        {
            Console.Error.WriteLine("Error: --mode must be \"full\" or \"read-only\"");
            Environment.ExitCode = 1;
            return;
        }
        account.Mode = modeVal;
        needsRelogin = true;
    }

    if (!string.IsNullOrEmpty(scopesVal))
    {
        account.Scopes = scopesVal.Split(',').Select(s => s.Trim()).Where(s => s.Length > 0).ToList();
        needsRelogin = true;
    }

    if (!string.IsNullOrEmpty(clientIdVal))
    {
        account.ClientId = clientIdVal;
        needsRelogin = true;
    }

    if (!string.IsNullOrEmpty(tenantVal))
    {
        account.TenantId = tenantVal;
        needsRelogin = true;
    }

    if (!string.IsNullOrEmpty(providerVal))
    {
        account.Provider = providerVal;
    }

    if (!string.IsNullOrEmpty(bridgeUrlVal))
    {
        account.BridgeUrl = bridgeUrlVal;
    }

    if (!string.IsNullOrEmpty(bridgeSecretVal))
    {
        account.BridgeSecret = bridgeSecretVal;
    }

    if (!string.IsNullOrEmpty(bridgeAccountVal))
    {
        account.BridgeAccount = bridgeAccountVal;
    }

    if (!readOnly && string.IsNullOrEmpty(modeVal) && string.IsNullOrEmpty(scopesVal)
        && string.IsNullOrEmpty(clientIdVal) && string.IsNullOrEmpty(tenantVal)
        && string.IsNullOrEmpty(providerVal) && string.IsNullOrEmpty(bridgeUrlVal)
        && string.IsNullOrEmpty(bridgeSecretVal) && string.IsNullOrEmpty(bridgeAccountVal))
    {
        Console.Error.WriteLine("Error: No settings to update. Use --read-only, --mode, --scopes, --client-id, --tenant, --provider, --bridge-url, --bridge-secret, or --bridge-account.");
        Environment.ExitCode = 1;
        return;
    }

    manager.Save();

    if (isJson)
    {
        Console.WriteLine(new JsonObject
        {
            ["success"] = true,
            ["alias"] = alias,
            ["needsRelogin"] = needsRelogin
        }.ToJsonString(OutlookCliJsonContext.Default.Options));
    }
    else
    {
        Console.WriteLine($"✓ Account \"{alias}\" updated.");
        if (needsRelogin)
        {
            Console.WriteLine($"  Note: Re-login required for changes to take effect.");
            Console.WriteLine($"  Run: outlook-cli auth login --account {alias}");
        }
    }
});
accountCommand.Subcommands.Add(setCommand);

rootCommand.Subcommands.Add(accountCommand);

// ════════════════════════════════════════════════════════
//  MAIL COMMANDS
// ════════════════════════════════════════════════════════

var mailCommand = new Command("mail", "Email operations");

// mail inbox
var inboxCommand = new Command("inbox", "List inbox messages");
var topOption = new Option<int?>("--top") { Description = "Number of messages" };
var unreadOption = new Option<bool>("--unread") { Description = "Show unread only" };
var folderOption = new Option<string?>("--folder") { Description = "Folder name (default: Inbox)" };
var skipOption = new Option<int?>("--skip") { Description = "Number of messages to skip" };
var pageOption = new Option<string?>("--page") { Description = "Page navigation: next or prev" };
inboxCommand.Options.Add(topOption);
inboxCommand.Options.Add(unreadOption);
inboxCommand.Options.Add(folderOption);
inboxCommand.Options.Add(skipOption);
inboxCommand.Options.Add(pageOption);

inboxCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var top = parseResult.GetValue(topOption) ?? 25;
    var unread = parseResult.GetValue(unreadOption);
    var folder = parseResult.GetValue(folderOption) ?? "Inbox";
    var skip = parseResult.GetValue(skipOption) ?? 0;
    var page = parseResult.GetValue(pageOption);

    // Handle --page next/prev
    if (!string.IsNullOrEmpty(page))
    {
        var saved = PageState.Get("mail-inbox");
        if (page == "next")
        {
            if (saved == null || !saved.Value.HasNextLink)
            {
                Console.Error.WriteLine("No more pages. You are at the last page of results.");
                Environment.ExitCode = 1;
                return;
            }
            skip = saved.Value.CurrentSkip + saved.Value.Top;
        }
        else if (page == "prev")
        {
            if (saved == null || saved.Value.CurrentSkip <= 0)
            {
                Console.Error.WriteLine("Already at the first page.");
                Environment.ExitCode = 1;
                return;
            }
            skip = Math.Max(0, saved.Value.CurrentSkip - saved.Value.Top);
        }
        else
        {
            Console.Error.WriteLine($"Invalid --page value: \"{page}\". Use \"next\" or \"prev\".");
            Environment.ExitCode = 1;
            return;
        }
    }

    try
    {
        // WHY BuildMailProvider instead of BuildClient + MailService:
        //   BuildMailProvider returns an IMailProvider which could be backed by Graph API or
        //   COM Bridge depending on account.Provider config. This is the provider abstraction
        //   pattern — the command handler doesn't know which backend is active.
        var mail = BuildMailProvider(acct, asEmail);
        var (messages, hasNextLink) = await mail.ListMessagesAsync(folder, top, unread, skip);

        if (messages.HasValue) LastResults.SaveResultIds(messages.Value, acct, "mail");
        PageState.Save("mail-inbox", skip, top,
            messages.HasValue && messages.Value.ValueKind == JsonValueKind.Array ? messages.Value.GetArrayLength() : 0,
            hasNextLink);

        await RenderOutput(messages, "mailList", fmt, isJson, outFile);

        // Show pagination hints on stderr
        var pageNum = skip / top + 1;
        if (hasNextLink)
            Console.Error.WriteLine($"\nPage {pageNum} — use --page next for more results");
        else if (skip > 0)
            Console.Error.WriteLine($"\nPage {pageNum} (last page) — use --page prev to go back");
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(inboxCommand);

// mail read
var readMsgIdArg = new Argument<string?>("messageId") { Description = "Message ID to read", DefaultValueFactory = _ => null! };
var readCommand = new Command("read", "Read a message");
var plainOption = new Option<bool>("--plain") { Description = "Request plain text body" };
var bodyPreviewOption = new Option<bool>("--body-preview") { Description = "Show only body preview (~255 chars)" };
var truncateOption = new Option<int?>("--truncate") { Description = "Truncate body to N characters" };
var readAttachmentsOption = new Option<bool>("--attachments") { Description = "Include attachment list in output" };
var readRedactOption = new Option<bool>("--redact") { Description = "Redact PII (emails, phones, SSNs, etc.)" };
var latestReplyOption = new Option<bool>("--latest-reply") { Description = "Extract only the latest reply, stripping quoted thread content" };
readCommand.Arguments.Add(readMsgIdArg);
readCommand.Options.Add(plainOption);
readCommand.Options.Add(bodyPreviewOption);
readCommand.Options.Add(truncateOption);
readCommand.Options.Add(readAttachmentsOption);
readCommand.Options.Add(readRedactOption);
readCommand.Options.Add(latestReplyOption);

readCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(readMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;
    var plain = parseResult.GetValue(plainOption);
    var usePreview = parseResult.GetValue(bodyPreviewOption);
    var truncateLen = parseResult.GetValue(truncateOption);
    var showAttachments = parseResult.GetValue(readAttachmentsOption);
    var redactPii = parseResult.GetValue(readRedactOption);
    var useLatestReply = parseResult.GetValue(latestReplyOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        var mail = BuildMailProvider(effectiveAccount, asEmail);
        var message = await mail.GetMessageAsync(msgId, plain);

        // Apply body transformations for large email handling
        if (message.HasValue && message.Value.ValueKind == JsonValueKind.Object)
        {
            if (usePreview)
            {
                message = MailService.ApplyBodyPreview(message.Value);
            }
            else if (truncateLen.HasValue)
            {
                message = MailService.ApplyTruncate(message.Value, truncateLen.Value);
            }
        }

        // Fetch attachment metadata if requested
        if (showAttachments && message.HasValue)
        {
            try
            {
                var attachments = await mail.ListAttachmentsAsync(msgId);
                if (attachments.HasValue)
                {
                    var obj = JsonNode.Parse(message.Value.GetRawText())?.AsObject();
                    if (obj != null)
                    {
                        obj["attachmentList"] = JsonNode.Parse(attachments.Value.GetRawText());
                        message = JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
                    }
                }
            }
            catch (Exception attEx)
            {
                Console.Error.WriteLine($"Warning: Could not fetch attachments: {attEx.Message}");
            }
        }

        // Apply --latest-reply extraction: strip quoted thread content so LLM agents
        // only see the most recent reply, saving tokens on long threads.
        if (useLatestReply && message.HasValue)
        {
            var obj = JsonNode.Parse(message.Value.GetRawText())?.AsObject();
            if (obj != null)
            {
                var body = obj["body"]?.AsObject();
                if (body != null)
                {
                    var contentType = body["contentType"]?.GetValue<string>() ?? "Text";
                    var content = body["content"]?.GetValue<string>() ?? "";
                    var (latestReply, wasStripped) = Microsoft.M365Tool.Cli.Output.ReplyExtractor.ExtractLatestReply(content, contentType);

                    // In JSON mode, preserve the full body AND add latestReply field so
                    // callers can access both. In non-JSON mode, replace the body content
                    // with just the extracted reply for cleaner display.
                    if (isJson || fmt == "json")
                    {
                        obj["latestReply"] = latestReply;
                        obj["_replyWasStripped"] = wasStripped;
                    }
                    else
                    {
                        body["content"] = latestReply;
                    }
                    message = JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
                }
            }
        }

        // Redact PII if requested
        if (redactPii && message.HasValue)
        {
            var redactor = new Microsoft.M365Tool.Common.Security.Redactor();
            var obj = JsonNode.Parse(message.Value.GetRawText())?.AsObject();
            if (obj != null)
            {
                if (obj["subject"] is JsonNode subj)
                    obj["subject"] = redactor.Redact(subj.GetValue<string>()).Redacted;
                if (obj["bodyPreview"] is JsonNode preview)
                    obj["bodyPreview"] = redactor.Redact(preview.GetValue<string>()).Redacted;
                if (obj["body"] is JsonObject body && body["content"] is JsonNode content)
                    body["content"] = redactor.Redact(content.GetValue<string>()).Redacted;
                message = JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
            }
        }

        await RenderOutput(message, "mailDetail", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(readCommand);

// mail search
var searchQueryArg = new Argument<string?>("query") { Description = "Search query (KQL)", DefaultValueFactory = _ => null! };
var searchCommand = new Command("search", "Search messages");
var searchTopOption = new Option<int?>("--top") { Description = "Number of results" };
var searchSkipOption = new Option<int?>("--skip") { Description = "Number of results to skip" };
var searchPageOption = new Option<string?>("--page") { Description = "Page navigation: next or prev" };
searchCommand.Arguments.Add(searchQueryArg);
searchCommand.Options.Add(searchTopOption);
searchCommand.Options.Add(searchSkipOption);
searchCommand.Options.Add(searchPageOption);

searchCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var query = parseResult.GetValue(searchQueryArg);
    var top = parseResult.GetValue(searchTopOption) ?? 25;
    var searchSkip = parseResult.GetValue(searchSkipOption) ?? 0;
    var searchPage = parseResult.GetValue(searchPageOption);

    if (string.IsNullOrEmpty(query) && string.IsNullOrEmpty(searchPage))
    {
        Console.Error.WriteLine("Error: query is required");
        Environment.ExitCode = 1;
        return;
    }

    // Handle --page next/prev
    if (!string.IsNullOrEmpty(searchPage))
    {
        var saved = PageState.Get("mail-search");
        if (searchPage == "next")
        {
            if (saved == null || !saved.Value.HasNextLink)
            {
                Console.Error.WriteLine("No more pages. You are at the last page of results.");
                Environment.ExitCode = 1;
                return;
            }
            searchSkip = saved.Value.CurrentSkip + saved.Value.Top;
        }
        else if (searchPage == "prev")
        {
            if (saved == null || saved.Value.CurrentSkip <= 0)
            {
                Console.Error.WriteLine("Already at the first page.");
                Environment.ExitCode = 1;
                return;
            }
            searchSkip = Math.Max(0, saved.Value.CurrentSkip - saved.Value.Top);
        }
        else
        {
            Console.Error.WriteLine($"Invalid --page value: \"{searchPage}\". Use \"next\" or \"prev\".");
            Environment.ExitCode = 1;
            return;
        }
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var (messages, hasNextLink) = await MailService.SearchMessagesAsync(client, query ?? "", top, searchSkip);

        if (messages.HasValue) LastResults.SaveResultIds(messages.Value, acct, "mail");
        PageState.Save("mail-search", searchSkip, top,
            messages.HasValue && messages.Value.ValueKind == JsonValueKind.Array ? messages.Value.GetArrayLength() : 0,
            hasNextLink);

        await RenderOutput(messages, "mailList", fmt, isJson, outFile);

        var pageNum = searchSkip / top + 1;
        if (hasNextLink)
            Console.Error.WriteLine($"\nPage {pageNum} — use --page next for more results");
        else if (searchSkip > 0)
            Console.Error.WriteLine($"\nPage {pageNum} (last page) — use --page prev to go back");
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(searchCommand);

// mail folders
var foldersCommand = new Command("folders", "List mail folders");
foldersCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);

    try
    {
        var client = BuildClient(acct, asEmail);
        var folders = await MailService.ListFoldersAsync(client);
        await RenderOutput(folders, "folderList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(foldersCommand);

// mail drafts — list draft emails (matches Node.js `mail drafts` command)
var draftsCommand = new Command("drafts", "List draft emails");
var draftsTopOption = new Option<int?>("--top") { Description = "Number of drafts" };
var draftsSkipOption = new Option<int?>("--skip") { Description = "Skip first N drafts" };
draftsCommand.Options.Add(draftsTopOption);
draftsCommand.Options.Add(draftsSkipOption);

draftsCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var top = parseResult.GetValue(draftsTopOption) ?? 25;
    var skip = parseResult.GetValue(draftsSkipOption) ?? 0;

    try
    {
        var (client, _, _) = BuildClientWithEmail(acct, asEmail);
        var (messages, _) = await MailService.ListMessagesAsync(client, "Drafts", top, false, skip);
        if (messages.HasValue) LastResults.SaveResultIds(messages.Value, acct, "mail");
        await RenderOutput(messages, "mailList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(draftsCommand);

// mail draft
var draftCommand = new Command("draft", "Create a draft email");
var draftToOption = new Option<string?>("--to") { Description = "Recipient email(s), comma-separated" };
var draftSubjectOption = new Option<string?>("--subject") { Description = "Email subject" };
var draftBodyOption = new Option<string?>("--body") { Description = "Email body text" };
var draftBodyFileOption = new Option<string?>("--body-file") { Description = "Read body from file (text or HTML)" };
var draftBodyTypeOption = new Option<string>("--body-content-type") { Description = "Body content type: Text or HTML", DefaultValueFactory = _ => "Text" };
var draftCcOption = new Option<string?>("--cc") { Description = "CC recipients (comma-separated)" };
var draftBccOption = new Option<string?>("--bcc") { Description = "BCC recipients (comma-separated)" };
var draftImportanceOption = new Option<string>("--importance") { Description = "Importance: low, normal, high", DefaultValueFactory = _ => "normal" };
var yesOption = new Option<bool>("--yes") { Description = "Skip confirmation" };
var draftTemplateVarsOption = new Option<string?>("--template-vars") { Description = "Template variables as key=value pairs (comma-separated)" };
draftCommand.Options.Add(draftToOption);
draftCommand.Options.Add(draftSubjectOption);
draftCommand.Options.Add(draftBodyOption);
draftCommand.Options.Add(draftBodyFileOption);
draftCommand.Options.Add(draftBodyTypeOption);
draftCommand.Options.Add(draftCcOption);
draftCommand.Options.Add(draftBccOption);
draftCommand.Options.Add(draftImportanceOption);
draftCommand.Options.Add(yesOption);
draftCommand.Options.Add(draftTemplateVarsOption);

draftCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var to = parseResult.GetValue(draftToOption);
    var subject = parseResult.GetValue(draftSubjectOption);
    var body = parseResult.GetValue(draftBodyOption);
    var bodyFile = parseResult.GetValue(draftBodyFileOption);
    var bodyContentType = parseResult.GetValue(draftBodyTypeOption);
    var cc = parseResult.GetValue(draftCcOption);
    var bcc = parseResult.GetValue(draftBccOption);
    var importance = parseResult.GetValue(draftImportanceOption);
    var yes = parseResult.GetValue(yesOption);
    var templateVarsValue = parseResult.GetValue(draftTemplateVarsOption);

    if (string.IsNullOrEmpty(to))
    {
        Console.Error.WriteLine("Error: --to is required");
        Environment.ExitCode = 1;
        return;
    }
    if (string.IsNullOrEmpty(subject))
    {
        Console.Error.WriteLine("Error: --subject is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(acct, "create draft");
        var (client, accountEmail, _) = BuildClientWithEmail(acct, asEmail);

        // Resolve body content
        var bodyContent = body ?? "";
        if (!string.IsNullOrEmpty(bodyFile) && File.Exists(bodyFile))
        {
            bodyContent = await File.ReadAllTextAsync(bodyFile);
            if (bodyFile.EndsWith(".html", StringComparison.OrdinalIgnoreCase) ||
                bodyFile.EndsWith(".htm", StringComparison.OrdinalIgnoreCase))
                bodyContentType = "HTML";
        }

        // WHY: Markdown templates get converted to email-safe HTML with variable
        // substitution. The .md extension triggers this pipeline so plain text
        // and HTML files pass through unchanged.
        if (bodyFile != null && bodyFile.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
        {
            var templateVars = ParseTemplateVars(templateVarsValue);
            var (content, contentType) = TemplateEngine.ProcessTemplate(
                bodyContent, templateVars);
            bodyContent = content;
            bodyContentType = contentType;
        }

        // Parse recipients
        var toRecipients = ParseRecipients(to, accountEmail);
        var draft = new JsonObject
        {
            ["subject"] = subject,
            ["body"] = new JsonObject
            {
                ["contentType"] = bodyContentType,
                ["content"] = bodyContent
            },
            ["toRecipients"] = toRecipients,
            ["importance"] = importance ?? "normal"
        };

        if (!string.IsNullOrEmpty(cc))
            draft["ccRecipients"] = ParseRecipients(cc, accountEmail);
        if (!string.IsNullOrEmpty(bcc))
            draft["bccRecipients"] = ParseRecipients(bcc, accountEmail);

        var result = await MailService.CreateDraftAsync(client, draft.ToJsonString());

        // Save the draft to last-results so `mail send 1` works immediately
        if (result.HasValue) LastResults.SaveResultIds(
            JsonDocument.Parse($"[{result.Value.GetRawText()}]").RootElement, acct, "mail");

        if (!isJson)
        {
            var draftSubject = result?.GetProperty("subject").GetString() ?? "(no subject)";
            Console.WriteLine($"\n✅ Draft created: 1");
            Console.WriteLine($"   To:      {to ?? "(none)"}");
            Console.WriteLine($"   Subject: {draftSubject}");
            Console.WriteLine($"   Send it: outlook-cli mail send 1");
            Console.WriteLine();
            return;
        }

        await RenderOutput(result, "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(draftCommand);

// mail reply
var replyMsgIdArg = new Argument<string?>("messageId") { Description = "Message ID to reply to", DefaultValueFactory = _ => null! };
var replyCommand = new Command("reply", "Create a reply draft");
var replyBodyOption = new Option<string?>("--body") { Description = "Reply body text" };
var replyBodyFileOption = new Option<string?>("--body-file") { Description = "Read body from file (text or HTML)" };
var replyBodyTypeOption = new Option<string>("--body-content-type") { Description = "Body content type: Text or HTML", DefaultValueFactory = _ => "Text" };
var replyAllOption = new Option<bool>("--all") { Description = "Reply to all recipients" };
var replyYesOption = new Option<bool>("--yes") { Description = "Skip confirmation" };
var replyTemplateVarsOption = new Option<string?>("--template-vars") { Description = "Template variables as key=value pairs (comma-separated)" };
replyCommand.Arguments.Add(replyMsgIdArg);
replyCommand.Options.Add(replyBodyOption);
replyCommand.Options.Add(replyBodyFileOption);
replyCommand.Options.Add(replyBodyTypeOption);
replyCommand.Options.Add(replyAllOption);
replyCommand.Options.Add(replyYesOption);
replyCommand.Options.Add(replyTemplateVarsOption);

replyCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(replyMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;
    var body = parseResult.GetValue(replyBodyOption);
    var bodyFile = parseResult.GetValue(replyBodyFileOption);
    var bodyContentType = parseResult.GetValue(replyBodyTypeOption);
    var replyAll = parseResult.GetValue(replyAllOption);
    var templateVarsValue = parseResult.GetValue(replyTemplateVarsOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(effectiveAccount, "reply");
        var client = BuildClient(effectiveAccount, asEmail);

        var bodyContent = body ?? "";
        if (!string.IsNullOrEmpty(bodyFile) && File.Exists(bodyFile))
        {
            bodyContent = await File.ReadAllTextAsync(bodyFile);
            if (bodyFile.EndsWith(".html", StringComparison.OrdinalIgnoreCase))
                bodyContentType = "HTML";
        }

        // WHY: Markdown templates get converted to email-safe HTML with variable
        // substitution, matching the draft command's behavior.
        if (bodyFile != null && bodyFile.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
        {
            var templateVars = ParseTemplateVars(templateVarsValue);
            var (content, contentType) = TemplateEngine.ProcessTemplate(
                bodyContent, templateVars);
            bodyContent = content;
            bodyContentType = contentType;
        }

        var result = await MailService.CreateReplyDraftAsync(client, msgId, bodyContent, bodyContentType ?? "Text", replyAll);
        await RenderOutput(result, "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(replyCommand);

// mail forward
var fwdMsgIdArg = new Argument<string?>("messageId") { Description = "Message ID to forward", DefaultValueFactory = _ => null! };
var forwardCommand = new Command("forward", "Create a forward draft");
var fwdToOption = new Option<string?>("--to") { Description = "Forward to address(es), comma-separated" };
var fwdCommentOption = new Option<string?>("--comment") { Description = "Add a comment" };
var fwdBodyFileOption = new Option<string?>("--body-file") { Description = "Read comment from file" };
var fwdYesOption = new Option<bool>("--yes") { Description = "Skip confirmation" };
var fwdTemplateVarsOption = new Option<string?>("--template-vars") { Description = "Template variables as key=value pairs (comma-separated)" };
forwardCommand.Arguments.Add(fwdMsgIdArg);
forwardCommand.Options.Add(fwdToOption);
forwardCommand.Options.Add(fwdCommentOption);
forwardCommand.Options.Add(fwdBodyFileOption);
forwardCommand.Options.Add(fwdYesOption);
forwardCommand.Options.Add(fwdTemplateVarsOption);

forwardCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(fwdMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;
    var to = parseResult.GetValue(fwdToOption);
    var comment = parseResult.GetValue(fwdCommentOption) ?? "";
    var bodyFile = parseResult.GetValue(fwdBodyFileOption);
    var templateVarsValue = parseResult.GetValue(fwdTemplateVarsOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        Environment.ExitCode = 1;
        return;
    }
    if (string.IsNullOrEmpty(to))
    {
        Console.Error.WriteLine("Error: --to is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(effectiveAccount, "forward");
        var (client, accountEmail, _) = BuildClientWithEmail(effectiveAccount, asEmail);

        if (!string.IsNullOrEmpty(bodyFile) && File.Exists(bodyFile))
            comment = await File.ReadAllTextAsync(bodyFile);

        // WHY: Markdown templates in forward comments get converted to HTML,
        // matching the draft and reply commands' template behavior.
        if (bodyFile != null && bodyFile.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
        {
            var templateVars = ParseTemplateVars(templateVarsValue);
            var (content, _) = TemplateEngine.ProcessTemplate(
                comment, templateVars);
            comment = content;
        }

        // Resolve "me" and aliases in the --to value
        var resolvedTokens = to.Split(',')
            .Select(t => ResolveRecipientToken(t.Trim(), accountEmail));
        var resolvedTo = string.Join(",", resolvedTokens);
        var result = await MailService.CreateForwardDraftAsync(client, msgId, resolvedTo, comment);
        await RenderOutput(result, "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(forwardCommand);

// mail move
var moveMsgIdArg = new Argument<string?>("messageId") { Description = "Message ID to move", DefaultValueFactory = _ => null! };
var moveCommand = new Command("move", "Move a message to a folder");
var moveFolderOption = new Option<string?>("--folder") { Description = "Destination folder name or ID" };
var moveYesOption = new Option<bool>("--yes") { Description = "Skip confirmation" };
moveCommand.Arguments.Add(moveMsgIdArg);
moveCommand.Options.Add(moveFolderOption);
moveCommand.Options.Add(moveYesOption);

moveCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(moveMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;
    var folder = parseResult.GetValue(moveFolderOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        Environment.ExitCode = 1;
        return;
    }
    if (string.IsNullOrEmpty(folder))
    {
        Console.Error.WriteLine("Error: --folder is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(effectiveAccount, "move message");
        var client = BuildClient(effectiveAccount, asEmail);
        var result = await MailService.MoveMessageAsync(client, msgId, folder);
        await RenderOutput(result, "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(moveCommand);

// mail flag
var flagMsgIdArg = new Argument<string?>("messageId") { Description = "Message ID to flag", DefaultValueFactory = _ => null! };
var flagCommand = new Command("flag", "Flag or unflag a message");
var unflagOption = new Option<bool>("--unflag") { Description = "Remove flag" };
flagCommand.Arguments.Add(flagMsgIdArg);
flagCommand.Options.Add(unflagOption);

flagCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(flagMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;
    var unflag = parseResult.GetValue(unflagOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(effectiveAccount, "flag message");
        var client = BuildClient(effectiveAccount, asEmail);
        var flagged = !unflag;
        await MailService.FlagMessageAsync(client, msgId, flagged);
        await RenderOutput(ToJsonElement(new SuccessResponse(true, MessageId: msgId, Flagged: flagged), OutlookCliJsonContext.Default.SuccessResponse), "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(flagCommand);

// mail mark-read
var markReadMsgIdArg = new Argument<string?>("messageId") { Description = "Message ID to mark", DefaultValueFactory = _ => null! };
var markReadCommand = new Command("mark-read", "Mark a message as read or unread");
var markUnreadOption = new Option<bool>("--unread") { Description = "Mark as unread instead" };
markReadCommand.Arguments.Add(markReadMsgIdArg);
markReadCommand.Options.Add(markUnreadOption);

markReadCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(markReadMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;
    var markUnread = parseResult.GetValue(markUnreadOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(effectiveAccount, "mark message read/unread");
        var client = BuildClient(effectiveAccount, asEmail);
        var isRead = !markUnread;
        await MailService.MarkReadAsync(client, msgId, isRead);
        await RenderOutput(ToJsonElement(new SuccessResponse(true, MessageId: msgId, IsRead: isRead), OutlookCliJsonContext.Default.SuccessResponse), "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(markReadCommand);

// mail send
var sendMsgIdArg = new Argument<string?>("messageId") { Description = "Draft message ID to send", DefaultValueFactory = _ => null! };
var sendCommand = new Command("send", "Send an existing draft");
var sendYesOption = new Option<bool>("--yes") { Description = "Skip confirmation" };
sendCommand.Arguments.Add(sendMsgIdArg);
sendCommand.Options.Add(sendYesOption);

sendCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(sendMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(effectiveAccount, "send draft");
        var client = BuildClient(effectiveAccount, asEmail);
        await MailService.SendDraftAsync(client, msgId);
        await RenderOutput(NodeToElement(new JsonObject { ["success"] = true, ["messageId"] = msgId, ["sent"] = true }), "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(sendCommand);

// mail delete
var deleteCommand = new Command("delete", "Delete a message (soft-delete to Deleted Items)");
var deleteMsgIdArg = new Argument<string?>("messageId") { Description = "Message ID or short ID", Arity = ArgumentArity.ZeroOrOne };
var deleteYesOption = new Option<bool>("--yes") { Description = "Skip confirmation" };
deleteCommand.Arguments.Add(deleteMsgIdArg);
deleteCommand.Options.Add(deleteYesOption);

deleteCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(deleteMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(effectiveAccount, "delete message");
        var client = BuildClient(effectiveAccount, asEmail);
        await MailService.DeleteMessageAsync(client, msgId);
        await RenderOutput(NodeToElement(new JsonObject { ["success"] = true, ["messageId"] = msgId, ["deleted"] = true }), "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(deleteCommand);

// mail attachments <messageId>
var attMsgIdArg = new Argument<string>("messageId") { Description = "Message ID or short ID" };
var attachmentsCommand = new Command("attachments", "List attachments on a message");
attachmentsCommand.Arguments.Add(attMsgIdArg);
attachmentsCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(attMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: Message ID is required.");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(effectiveAccount, asEmail);
        var attachments = await MailService.ListAttachmentsAsync(client, msgId);
        await RenderOutput(attachments, "attachmentList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(attachmentsCommand);

// mail download-attachment <messageId> <attachmentId>
var dlMsgIdArg = new Argument<string>("messageId") { Description = "Message ID or short ID" };
var dlAttIdArg = new Argument<string>("attachmentId") { Description = "Attachment ID" };
var outputDirOption = new Option<string>("--output-dir") { Description = "Directory to save attachment", DefaultValueFactory = _ => "." };
var downloadAttachmentCommand = new Command("download-attachment", "Download an attachment to a file");
downloadAttachmentCommand.Arguments.Add(dlMsgIdArg);
downloadAttachmentCommand.Arguments.Add(dlAttIdArg);
downloadAttachmentCommand.Options.Add(outputDirOption);
downloadAttachmentCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var (msgId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(dlMsgIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;
    var attId = parseResult.GetValue(dlAttIdArg)!;
    var dir = parseResult.GetValue(outputDirOption)!;

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: Message ID is required.");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(effectiveAccount, asEmail);
        var attachment = await MailService.GetAttachmentAsync(client, msgId, attId);

        if (!attachment.HasValue ||
            !attachment.Value.TryGetProperty("contentBytes", out var contentProp))
        {
            Console.Error.WriteLine("Error: Attachment has no downloadable content.");
            Environment.ExitCode = 1;
            return;
        }

        Directory.CreateDirectory(dir);
        var name = attachment.Value.TryGetProperty("name", out var nameProp)
            ? nameProp.GetString() ?? $"attachment-{attId}"
            : $"attachment-{attId}";
        var filePath = Path.Combine(dir, name);
        var bytes = Convert.FromBase64String(contentProp.GetString()!);
        await File.WriteAllBytesAsync(filePath, bytes);

        var size = attachment.Value.TryGetProperty("size", out var sizeProp) ? sizeProp.GetInt64() : bytes.Length;
        Console.WriteLine($"Downloaded: {filePath} ({FormatFileSize(size)})");
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
mailCommand.Subcommands.Add(downloadAttachmentCommand);

rootCommand.Subcommands.Add(mailCommand);

// ════════════════════════════════════════════════════════
//  CALENDAR COMMANDS
// ════════════════════════════════════════════════════════

var calendarCommand = new Command("calendar", "Calendar operations");

// Shared calendar options
var timezoneOption = new Option<string?>("--timezone") { Description = "Timezone (e.g. America/Los_Angeles)" };

// calendar today
var todayCommand = new Command("today", "Show today's events");
todayCommand.Options.Add(timezoneOption);

todayCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var tz = parseResult.GetValue(timezoneOption);

    try
    {
        var cal = BuildCalendarProvider(acct, asEmail);
        var events = await cal.GetTodayEventsAsync(tz);
        if (events.HasValue) LastResults.SaveResultIds(events.Value, acct, "calendar");
        await RenderOutput(events, "eventList", fmt, isJson, outFile, "Today");
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
calendarCommand.Subcommands.Add(todayCommand);

// calendar week
var weekCommand = new Command("week", "Show this week's events");
var weekTzOption = new Option<string?>("--timezone") { Description = "Timezone" };
weekCommand.Options.Add(weekTzOption);

weekCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var tz = parseResult.GetValue(weekTzOption);

    try
    {
        var client = BuildClient(acct, asEmail);
        var events = await CalendarService.GetWeekEventsAsync(client, tz);
        if (events.HasValue) LastResults.SaveResultIds(events.Value, acct, "calendar");
        await RenderOutput(events, "eventList", fmt, isJson, outFile, "This Week");
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
calendarCommand.Subcommands.Add(weekCommand);

// calendar range
var rangeCommand = new Command("range", "Show events in a date range");
var rangeStartOption = new Option<string?>("--start") { Description = "Start date (ISO 8601)" };
var rangeEndOption = new Option<string?>("--end") { Description = "End date (ISO 8601)" };
var rangeTzOption = new Option<string?>("--timezone") { Description = "Timezone" };
rangeCommand.Options.Add(rangeStartOption);
rangeCommand.Options.Add(rangeEndOption);
rangeCommand.Options.Add(rangeTzOption);

rangeCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var start = parseResult.GetValue(rangeStartOption);
    var end = parseResult.GetValue(rangeEndOption);
    var tz = parseResult.GetValue(rangeTzOption);

    if (string.IsNullOrEmpty(start) || string.IsNullOrEmpty(end))
    {
        Console.Error.WriteLine("Error: --start and --end are required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var events = await CalendarService.GetEventsInRangeAsync(client, start, end, tz);
        if (events.HasValue) LastResults.SaveResultIds(events.Value, acct, "calendar");
        await RenderOutput(events, "eventList", fmt, isJson, outFile, $"{start} to {end}");
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
calendarCommand.Subcommands.Add(rangeCommand);

// calendar view
var viewEventIdArg = new Argument<string?>("eventId") { Description = "Event ID to view", DefaultValueFactory = _ => null! };
var viewCalCommand = new Command("view", "View event details");
viewCalCommand.Arguments.Add(viewEventIdArg);

viewCalCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (eventId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(viewEventIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;

    if (string.IsNullOrEmpty(eventId))
    {
        Console.Error.WriteLine("Error: eventId is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(effectiveAccount, asEmail);
        var evt = await CalendarService.GetEventAsync(client, eventId);
        await RenderOutput(evt, "eventDetail", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
calendarCommand.Subcommands.Add(viewCalCommand);

// calendar list-calendars
var listCalendarsCommand = new Command("list-calendars", "List all calendars");
listCalendarsCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);

    try
    {
        var client = BuildClient(acct, asEmail);
        var calendars = await CalendarService.ListCalendarsAsync(client);
        await RenderOutput(calendars, "calendarList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
calendarCommand.Subcommands.Add(listCalendarsCommand);

// calendar create
var createEventCommand = new Command("create", "Create a calendar event");
var createSubjectOption = new Option<string?>("--subject") { Description = "Event subject" };
var createStartOption = new Option<string?>("--start") { Description = "Start date/time (ISO 8601)" };
var createEndOption = new Option<string?>("--end") { Description = "End date/time (ISO 8601)" };
var createTzOption = new Option<string?>("--timezone") { Description = "Timezone" };
var createBodyOption = new Option<string?>("--body") { Description = "Event body/description" };
var createBodyFileOption = new Option<string?>("--body-file") { Description = "Read body from file (text or HTML)" };
var createBodyTypeOption = new Option<string>("--body-content-type") { Description = "Body content type: Text or HTML", DefaultValueFactory = _ => "Text" };
var createLocationOption = new Option<string?>("--location") { Description = "Event location" };
var createAttendeesOption = new Option<string?>("--attendees") { Description = "Attendee emails (comma-separated)" };
var createYesOption = new Option<bool>("--yes") { Description = "Skip confirmation" };
createEventCommand.Options.Add(createSubjectOption);
createEventCommand.Options.Add(createStartOption);
createEventCommand.Options.Add(createEndOption);
createEventCommand.Options.Add(createTzOption);
createEventCommand.Options.Add(createBodyOption);
createEventCommand.Options.Add(createBodyFileOption);
createEventCommand.Options.Add(createBodyTypeOption);
createEventCommand.Options.Add(createLocationOption);
createEventCommand.Options.Add(createAttendeesOption);
createEventCommand.Options.Add(createYesOption);

createEventCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var subject = parseResult.GetValue(createSubjectOption);
    var start = parseResult.GetValue(createStartOption);
    var end = parseResult.GetValue(createEndOption);
    var tz = parseResult.GetValue(createTzOption) ?? TimeZoneInfo.Local.Id;
    var body = parseResult.GetValue(createBodyOption);
    var bodyFile = parseResult.GetValue(createBodyFileOption);
    var bodyContentType = parseResult.GetValue(createBodyTypeOption);
    var location = parseResult.GetValue(createLocationOption);
    var attendees = parseResult.GetValue(createAttendeesOption);

    if (string.IsNullOrEmpty(subject))
    {
        Console.Error.WriteLine("Error: --subject is required");
        Environment.ExitCode = 1;
        return;
    }
    if (string.IsNullOrEmpty(start) || string.IsNullOrEmpty(end))
    {
        Console.Error.WriteLine("Error: --start and --end are required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(acct, "create event");
        var client = BuildClient(acct, asEmail);

        var eventData = new JsonObject
        {
            ["subject"] = subject,
            ["start"] = new JsonObject { ["dateTime"] = start, ["timeZone"] = tz },
            ["end"] = new JsonObject { ["dateTime"] = end, ["timeZone"] = tz }
        };

        // Resolve body content
        if (!string.IsNullOrEmpty(body) || !string.IsNullOrEmpty(bodyFile))
        {
            var bodyContent = body ?? "";
            if (!string.IsNullOrEmpty(bodyFile) && File.Exists(bodyFile))
            {
                bodyContent = await File.ReadAllTextAsync(bodyFile);
                if (bodyFile.EndsWith(".html", StringComparison.OrdinalIgnoreCase))
                    bodyContentType = "HTML";
            }
            eventData["body"] = new JsonObject { ["contentType"] = bodyContentType, ["content"] = bodyContent };
        }

        if (!string.IsNullOrEmpty(location))
            eventData["location"] = new JsonObject { ["displayName"] = location };

        if (!string.IsNullOrEmpty(attendees))
        {
            var attendeeArray = new JsonArray();
            foreach (var email in attendees.Split(','))
            {
                var resolved = AliasManager.ResolveAlias(email.Trim());
                attendeeArray.Add((JsonNode)new JsonObject
                {
                    ["emailAddress"] = new JsonObject { ["address"] = resolved },
                    ["type"] = "required"
                });
            }
            eventData["attendees"] = attendeeArray;
        }

        var result = await CalendarService.CreateEventAsync(client, eventData.ToJsonString());
        await RenderOutput(result, "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
calendarCommand.Subcommands.Add(createEventCommand);

// calendar delete
var deleteEventCommand = new Command("delete", "Delete a calendar event");
var deleteEventIdArg = new Argument<string?>("eventId") { Description = "Event ID to delete", Arity = ArgumentArity.ZeroOrOne };
var deleteEventYesOption = new Option<bool>("--yes") { Description = "Skip confirmation" };
deleteEventCommand.Arguments.Add(deleteEventIdArg);
deleteEventCommand.Options.Add(deleteEventYesOption);
deleteEventCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var (eventId, resolvedAccount) = LastResults.ResolveId(parseResult.GetValue(deleteEventIdArg));

    // If the short ID resolved to an account and the user didn't explicitly pass --account,
    // use the stored account so the command targets the correct mailbox automatically.
    var effectiveAccount = acct ?? resolvedAccount;

    if (string.IsNullOrEmpty(eventId))
    {
        Console.Error.WriteLine("Error: eventId is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        AssertWriteAllowed(effectiveAccount, "delete event");
        var client = BuildClient(effectiveAccount, asEmail);
        await CalendarService.DeleteEventAsync(client, eventId);
        await RenderOutput(NodeToElement(new JsonObject { ["success"] = true, ["eventId"] = eventId, ["deleted"] = true }), "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
calendarCommand.Subcommands.Add(deleteEventCommand);

rootCommand.Subcommands.Add(calendarCommand);

// ════════════════════════════════════════════════════════
//  CONTACTS COMMANDS
// ════════════════════════════════════════════════════════

var contactsCommand = new Command("contacts", "Contacts and aliases");

// contacts search
var contactSearchQueryArg = new Argument<string?>("query") { Description = "Search query", DefaultValueFactory = _ => null! };
var contactSearchCommand = new Command("search", "Search contacts and global address list");
var contactTopOption = new Option<int?>("--top") { Description = "Number of results" };
contactSearchCommand.Arguments.Add(contactSearchQueryArg);
contactSearchCommand.Options.Add(contactTopOption);

contactSearchCommand.SetAction(async (parseResult) =>
{
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var query = parseResult.GetValue(contactSearchQueryArg);
    var top = parseResult.GetValue(contactTopOption) ?? 25;

    if (string.IsNullOrEmpty(query))
    {
        Console.Error.WriteLine("Error: query is required");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        var contacts = BuildContactsProvider(acct, asEmail);
        var results = await contacts.SearchContactsAsync(query, top);

        // Convert List<JsonElement> to a JSON array for output
        var jsonArray = JsonSerializer.Serialize(results, OutlookCliJsonContext.Default.ListJsonElement);
        var arrayElement = JsonDocument.Parse(jsonArray).RootElement;
        await RenderOutput(arrayElement, "contactList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, parseResult.GetValue(verboseOption))); Environment.ExitCode = 1; }
});
contactsCommand.Subcommands.Add(contactSearchCommand);

// contacts alias
var aliasCommand = new Command("alias", "Manage contact aliases (local shortcuts for email addresses)");

// alias set
var aliasNameArg = new Argument<string>("name") { Description = "Alias name (e.g., \"fred\")" };
var aliasEmailArg = new Argument<string>("email") { Description = "Email address" };
var aliasSetCommand = new Command("set", "Create or update an alias (e.g. \"fred\" → \"freddie@outlook.com\")");
aliasSetCommand.Arguments.Add(aliasNameArg);
aliasSetCommand.Arguments.Add(aliasEmailArg);

aliasSetCommand.SetAction(async (parseResult) =>
{
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var name = parseResult.GetValue(aliasNameArg);
    var email = parseResult.GetValue(aliasEmailArg);

    if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(email))
    {
        Console.Error.WriteLine("Error: Both alias name and email are required.");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        var (resolvedName, resolvedEmail) = AliasManager.SetAlias(name, email);
        await RenderOutput(NodeToElement(new JsonObject { ["name"] = resolvedName, ["email"] = resolvedEmail }), "generic", fmt, isJson, outFile);
        if (!isJson && string.IsNullOrEmpty(fmt))
            Console.WriteLine($"✓ Alias \"{resolvedName}\" → {resolvedEmail}");
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"Error: {ex.Message}");
        Environment.ExitCode = 1;
    }
});
aliasCommand.Subcommands.Add(aliasSetCommand);

// alias remove
var aliasRemoveNameArg = new Argument<string>("name") { Description = "Alias name to remove" };
var aliasRemoveCommand = new Command("remove", "Remove an alias");
aliasRemoveCommand.Arguments.Add(aliasRemoveNameArg);

aliasRemoveCommand.SetAction(async (parseResult) =>
{
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);
    var name = parseResult.GetValue(aliasRemoveNameArg);

    if (string.IsNullOrEmpty(name))
    {
        Console.Error.WriteLine("Error: Alias name is required.");
        Environment.ExitCode = 1;
        return;
    }

    try
    {
        var (resolvedName, resolvedEmail) = AliasManager.RemoveAlias(name);
        await RenderOutput(NodeToElement(new JsonObject { ["name"] = resolvedName, ["email"] = resolvedEmail }), "generic", fmt, isJson, outFile);
        if (!isJson && string.IsNullOrEmpty(fmt))
            Console.WriteLine($"✓ Alias \"{resolvedName}\" removed (was → {resolvedEmail})");
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"Error: {ex.Message}");
        Environment.ExitCode = 1;
    }
});
aliasCommand.Subcommands.Add(aliasRemoveCommand);

// alias list
var aliasListCommand = new Command("list", "List all aliases");
aliasListCommand.SetAction(async (parseResult) =>
{
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);
    var outFile = parseResult.GetValue(outputOption);

    var aliases = AliasManager.ListAliases();
    var aliasArray = new JsonArray();
    foreach (var a in aliases)
        aliasArray.Add((JsonNode)new JsonObject { ["name"] = a.Name, ["email"] = a.Email });
    var arrayElement = JsonDocument.Parse(aliasArray.ToJsonString()).RootElement.Clone();
    await RenderOutput(arrayElement, "aliasList", fmt, isJson, outFile);

    if (!isJson && string.IsNullOrEmpty(fmt))
    {
        if (aliases.Count == 0)
        {
            Console.WriteLine("No aliases configured. Add one with: outlook-cli contacts alias set fred freddie@outlook.com");
        }
        else
        {
            Console.WriteLine("\nAliases:");
            foreach (var a in aliases)
                Console.WriteLine($"  {a.Name} → {a.Email}");
        }
    }
});
aliasCommand.Subcommands.Add(aliasListCommand);

contactsCommand.Subcommands.Add(aliasCommand);
rootCommand.Subcommands.Add(contactsCommand);

// ═══════════════════════════════════════════════════════════════════════════
// DRIVE COMMAND — OneDrive file operations
// ═══════════════════════════════════════════════════════════════════════════

var driveCommand = new Command("drive") { Description = "OneDrive file operations" };

// drive list [path]
var driveListCommand = new Command("list") { Description = "List files and folders" };
var drivePathArg = new Argument<string?>("path") { Description = "Folder path (default: root)", Arity = ArgumentArity.ZeroOrOne };
var driveTopOption = new Option<int>("--top") { Description = "Max items to return", DefaultValueFactory = _ => 50 };
driveListCommand.Arguments.Add(drivePathArg);
driveListCommand.Options.Add(driveTopOption);
driveListCommand.SetAction(async (parseResult) =>
{
    var folderPath = parseResult.GetValue(drivePathArg);
    var top = parseResult.GetValue(driveTopOption);
    var acctAlias = parseResult.GetValue(accountOption);
    var asUser = parseResult.GetValue(asOption);
    var useJson = parseResult.GetValue(jsonOption);

    var client = BuildClient(acctAlias, asUser);
    var result = await DriveService.ListFilesAsync(client, folderPath, top);

    if (useJson)
    {
        Console.WriteLine(result?.ToString() ?? "null");
    }
    else if (result?.TryGetProperty("value", out var items) == true)
    {
        Console.WriteLine();
        Console.WriteLine("  Name                                    Size        Type      Modified");
        Console.WriteLine("  " + new string('─', 75));
        foreach (var item in items.EnumerateArray())
        {
            var name = item.GetProperty("name").GetString() ?? "";
            var isFolder = item.TryGetProperty("folder", out _);
            var size = isFolder ? "—" : DriveService.FormatFileSize(item.TryGetProperty("size", out var s) ? s.GetInt64() : 0);
            var type = isFolder ? "📁 Folder" : "📄 File  ";
            var modified = item.TryGetProperty("lastModifiedDateTime", out var dt)
                ? DateTime.Parse(dt.GetString()!).ToShortDateString() : "—";
            Console.WriteLine($"  {name,-40} {size,10}  {type}  {modified}");
        }
        Console.WriteLine($"\n  {items.GetArrayLength()} item(s)");
    }
});
driveCommand.Subcommands.Add(driveListCommand);

// drive upload <localFile> [remotePath]
var driveUploadCommand = new Command("upload") { Description = "Upload a file to OneDrive" };
var driveLocalFileArg = new Argument<string>("localFile") { Description = "Local file path" };
var driveRemotePathArg = new Argument<string?>("remotePath") { Description = "Remote path", Arity = ArgumentArity.ZeroOrOne };
driveUploadCommand.Arguments.Add(driveLocalFileArg);
driveUploadCommand.Arguments.Add(driveRemotePathArg);
driveUploadCommand.SetAction(async (parseResult) =>
{
    var localFile = parseResult.GetValue(driveLocalFileArg)!;
    var remotePath = parseResult.GetValue(driveRemotePathArg);
    var acctAlias = parseResult.GetValue(accountOption);
    var asUser = parseResult.GetValue(asOption);

    AssertWriteAllowed(acctAlias, "upload file");

    var content = File.ReadAllBytes(localFile);
    if (content.Length > 4 * 1024 * 1024)
    {
        Console.Error.WriteLine("Error: File exceeds 4MB. Large file upload sessions are not yet supported.");
        return;
    }

    var client = BuildClient(acctAlias, asUser);
    var dest = remotePath ?? Path.GetFileName(localFile);
    await DriveService.UploadFileAsync(client, dest, content);
    Console.WriteLine($"✓ Uploaded: {dest} ({DriveService.FormatFileSize(content.Length)})");
});
driveCommand.Subcommands.Add(driveUploadCommand);

// drive download <itemId> [localPath]
var driveDownloadCommand = new Command("download") { Description = "Download a file from OneDrive" };
var driveItemIdArg = new Argument<string>("itemId") { Description = "OneDrive item ID" };
var driveLocalPathArg = new Argument<string?>("localPath") { Description = "Local file name", Arity = ArgumentArity.ZeroOrOne };
var driveOutputDirOption = new Option<string>("--output-dir") { Description = "Output directory", DefaultValueFactory = _ => "." };
driveDownloadCommand.Arguments.Add(driveItemIdArg);
driveDownloadCommand.Arguments.Add(driveLocalPathArg);
driveDownloadCommand.Options.Add(driveOutputDirOption);
driveDownloadCommand.SetAction(async (parseResult) =>
{
    var itemId = parseResult.GetValue(driveItemIdArg)!;
    var localPath = parseResult.GetValue(driveLocalPathArg);
    var outputDir = parseResult.GetValue(driveOutputDirOption) ?? ".";
    var acctAlias = parseResult.GetValue(accountOption);
    var asUser = parseResult.GetValue(asOption);

    var client = BuildClient(acctAlias, asUser);
    var meta = await DriveService.GetFileMetadataAsync(client, itemId);
    var fileName = localPath ?? meta?.GetProperty("name").GetString() ?? "download";
    var fileSize = meta?.TryGetProperty("size", out var sz) == true ? sz.GetInt64() : 0;

    Directory.CreateDirectory(outputDir);
    var fullPath = Path.Combine(outputDir, fileName);

    var bytes = await DriveService.DownloadFileAsync(client, itemId);
    File.WriteAllBytes(fullPath, bytes);
    Console.WriteLine($"✓ Downloaded: {fullPath} ({DriveService.FormatFileSize(fileSize)})");
});
driveCommand.Subcommands.Add(driveDownloadCommand);

// drive search <query>
var driveSearchCommand = new Command("search") { Description = "Search for files" };
var driveQueryArg = new Argument<string>("query") { Description = "Search query" };
var driveSearchTopOption = new Option<int>("--top") { Description = "Max results", DefaultValueFactory = _ => 25 };
driveSearchCommand.Arguments.Add(driveQueryArg);
driveSearchCommand.Options.Add(driveSearchTopOption);
driveSearchCommand.SetAction(async (parseResult) =>
{
    var query = parseResult.GetValue(driveQueryArg)!;
    var top = parseResult.GetValue(driveSearchTopOption);
    var acctAlias = parseResult.GetValue(accountOption);
    var asUser = parseResult.GetValue(asOption);
    var useJson = parseResult.GetValue(jsonOption);

    var client = BuildClient(acctAlias, asUser);
    var result = await DriveService.SearchFilesAsync(client, query, top);

    if (useJson)
    {
        Console.WriteLine(result?.ToString() ?? "null");
    }
    else if (result?.TryGetProperty("value", out var items) == true)
    {
        Console.WriteLine($"\n  {items.GetArrayLength()} result(s) for \"{query}\":\n");
        foreach (var item in items.EnumerateArray())
        {
            var name = item.GetProperty("name").GetString() ?? "";
            var isFolder = item.TryGetProperty("folder", out _);
            var size = isFolder ? "folder" : DriveService.FormatFileSize(item.TryGetProperty("size", out var s) ? s.GetInt64() : 0);
            Console.WriteLine($"  {name} ({size})");
            if (item.TryGetProperty("webUrl", out var url))
                Console.WriteLine($"    {url.GetString()}");
        }
    }
});
driveCommand.Subcommands.Add(driveSearchCommand);

// drive mkdir <name> [parentPath]
var driveMkdirCommand = new Command("mkdir") { Description = "Create a folder" };
var driveFolderNameArg = new Argument<string>("name") { Description = "Folder name" };
var driveMkdirParentArg = new Argument<string?>("parentPath") { Description = "Parent folder path", Arity = ArgumentArity.ZeroOrOne };
driveMkdirCommand.Arguments.Add(driveFolderNameArg);
driveMkdirCommand.Arguments.Add(driveMkdirParentArg);
driveMkdirCommand.SetAction(async (parseResult) =>
{
    var name = parseResult.GetValue(driveFolderNameArg)!;
    var parentPath = parseResult.GetValue(driveMkdirParentArg);
    var acctAlias = parseResult.GetValue(accountOption);
    var asUser = parseResult.GetValue(asOption);

    AssertWriteAllowed(acctAlias, "create folder");

    var client = BuildClient(acctAlias, asUser);
    await DriveService.CreateFolderAsync(client, name, parentPath);
    Console.WriteLine($"✓ Created folder: {name}");
});
driveCommand.Subcommands.Add(driveMkdirCommand);

rootCommand.Subcommands.Add(driveCommand);

// ═══════════════════════════════════════════════════════════════════════════
// LOG COMMAND — query and summarize the operations log
// ═══════════════════════════════════════════════════════════════════════════

var logCommand = new Command("log") { Description = "Search and summarize the operations log" };

// log search
var logSearchCommand = new Command("search") { Description = "Search the operations log" };
var logAccountOption = new Option<string?>("--account") { Description = "Filter by account alias" };
var logOperationOption = new Option<string?>("--operation") { Description = "Filter by command/operation name" };
var logSinceOption = new Option<string?>("--since") { Description = "Only operations after this date (ISO 8601)" };
var logStatusOption = new Option<string?>("--status") { Description = "Filter by status (started, completed, failed)" };
var logCorrelationOption = new Option<string?>("--correlation-id") { Description = "Find all operations with this correlation ID" };
var logLimitOption = new Option<int>("--limit") { Description = "Max results (default: 50)", DefaultValueFactory = _ => 50 };

logSearchCommand.Options.Add(logAccountOption);
logSearchCommand.Options.Add(logOperationOption);
logSearchCommand.Options.Add(logSinceOption);
logSearchCommand.Options.Add(logStatusOption);
logSearchCommand.Options.Add(logCorrelationOption);
logSearchCommand.Options.Add(logLimitOption);

logSearchCommand.SetAction((parseResult) =>
{
    var isJson = parseResult.GetValue(jsonOption) || parseResult.GetValue(formatOption) == "json";
    var acct = parseResult.GetValue(logAccountOption);
    var op = parseResult.GetValue(logOperationOption);
    var since = parseResult.GetValue(logSinceOption);
    var status = parseResult.GetValue(logStatusOption);
    var corrId = parseResult.GetValue(logCorrelationOption);
    var limit = parseResult.GetValue(logLimitOption);

    try
    {
        var db = OperationsDb.Instance;
        List<OperationRecord> results;

        if (!string.IsNullOrEmpty(corrId))
            results = db.ListByCorrelationId(corrId);
        else
            results = db.ListOperations(acct, op, status, since, limit);

        if (isJson)
        {
            Console.WriteLine(JsonSerializer.Serialize(results, OutlookCliJsonContext.Default.ListOperationRecord));
        }
        else
        {
            Console.WriteLine(FormatOperationsTable(results));
        }
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"Error reading operations log: {ex.Message}");
        Console.Error.WriteLine("The database may not exist yet. Run any command first to initialize it.");
        Environment.ExitCode = 1;
    }
});

logCommand.Subcommands.Add(logSearchCommand);

// log summary
var logSummaryCommand = new Command("summary") { Description = "Show operations summary and statistics" };
var logDaysOption = new Option<int>("--days") { Description = "Number of days to summarize (default: 7)", DefaultValueFactory = _ => 7 };
logSummaryCommand.Options.Add(logDaysOption);

logSummaryCommand.SetAction((parseResult) =>
{
    var isJson = parseResult.GetValue(jsonOption) || parseResult.GetValue(formatOption) == "json";
    var days = parseResult.GetValue(logDaysOption);

    try
    {
        var db = OperationsDb.Instance;
        var summary = db.GetSummary(days);

        if (isJson)
        {
            Console.WriteLine(JsonSerializer.Serialize(summary, OutlookCliJsonContext.Default.OperationsSummary));
        }
        else
        {
            Console.WriteLine(FormatSummaryText(summary));
        }
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"Error reading operations log: {ex.Message}");
        Console.Error.WriteLine("The database may not exist yet. Run any command first to initialize it.");
        Environment.ExitCode = 1;
    }
});

logCommand.Subcommands.Add(logSummaryCommand);
rootCommand.Subcommands.Add(logCommand);

// ── Log text formatters ──

static string FormatOperationsTable(List<OperationRecord> ops)
{
    if (ops.Count == 0) return "No operations found.";

    var lines = new List<string> { "" };
    lines.Add($"{Pad("Started", 20)} {Pad("Account", 22)} {Pad("Command", 18)} {Pad("Status", 10)} {Pad("Duration", 10)} {Pad("Correlation", 12)}");
    lines.Add(new string('─', 96));

    foreach (var op in ops)
    {
        var dur = op.DurationMs != null ? $"{op.DurationMs}ms" : "-";
        lines.Add($"{Pad(op.StartedAt ?? "", 20)} {Pad(Truncate(op.Account, 20), 22)} {Pad(Truncate(op.Command, 16), 18)} {Pad(op.Status, 10)} {Pad(dur, 10)} {Pad(Truncate(op.CorrelationId ?? "", 10), 12)}");
    }

    lines.Add("");
    lines.Add($"{ops.Count} operation(s)");
    return string.Join(Environment.NewLine, lines);
}

static string FormatSummaryText(OperationsSummary s)
{
    var lines = new List<string> { "" };
    lines.Add("  outlook-cli operations summary");
    lines.Add($"  Period: last {s.Days} day(s) (since {s.Since[..10]})");
    lines.Add("  ────────────────────────────────────────────");
    lines.Add("");
    lines.Add($"  Total operations:    {s.Total}");
    lines.Add($"  Errors:              {s.Errors} ({s.ErrorRate}%)");
    lines.Add($"  Avg latency:         {(s.AvgLatencyMs != null ? s.AvgLatencyMs + "ms" : "n/a")}");
    lines.Add($"  Throttle events:     {s.Throttled}");
    lines.Add("");

    if (s.PerDay.Count > 0)
    {
        lines.Add("  Operations per day:");
        foreach (var d in s.PerDay)
        {
            var bar = new string('█', Math.Min((int)Math.Ceiling(d.Count / 2.0), 40));
            lines.Add($"    {d.Day}  {Pad(d.Count.ToString(), 5)} {bar}");
        }
        lines.Add("");
    }

    if (s.TopOperations.Count > 0)
    {
        lines.Add("  Top commands:");
        foreach (var op in s.TopOperations)
            lines.Add($"    {Pad(op.Command, 25)} {op.Count}");
        lines.Add("");
    }

    if (s.PerAccount.Count > 0)
    {
        lines.Add("  Per-account breakdown:");
        lines.Add($"    {Pad("Account", 25)} {Pad("Total", 8)} {Pad("Errors", 8)} {Pad("Avg ms", 8)}");
        lines.Add("    " + new string('─', 51));
        foreach (var a in s.PerAccount)
            lines.Add($"    {Pad(Truncate(a.Account, 23), 25)} {Pad(a.Total.ToString(), 8)} {Pad(a.Errors.ToString(), 8)} {Pad(a.AvgLatencyMs?.ToString() ?? "-", 8)}");
        lines.Add("");
    }

    return string.Join(Environment.NewLine, lines);
}

static string Truncate(string str, int max)
{
    if (string.IsNullOrEmpty(str)) return "";
    return str.Length > max ? str[..(max - 1)] + "…" : str;
}

static string Pad(string str, int width)
{
    str ??= "";
    return str.Length >= width ? str[..width] : str + new string(' ', width - str.Length);
}

// ═══════════════════════════════════════════════════════════════════════════
// DOCTOR COMMAND — system health check
// ═══════════════════════════════════════════════════════════════════════════

var doctorCommand = new Command("doctor") { Description = "Check system health and configuration" };
doctorCommand.SetAction((parseResult) =>
{
    var fmt = parseResult.GetValue(formatOption);
    var isJson = parseResult.GetValue(jsonOption);

    // Gather checks
    var configDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".outlook-cli");
    var configExists = Directory.Exists(configDir);
    var dbPath = OperationsDb.DefaultDbPath;
    var dbExists = File.Exists(dbPath);

    int accountCount = 0;
    string? defaultAccount = null;
    int cacheCount = 0;
    bool accountsReadable = true;
    bool cachesReadable = true;

    try
    {
        var manager = AccountManager.Instance;
        var accounts = manager.ListAccounts();
        accountCount = accounts.Count;
        defaultAccount = manager.GetDefaultAlias();
    }
    catch { accountsReadable = false; }

    try
    {
        cacheCount = configExists
            ? Directory.GetFiles(configDir, "cache-*.enc").Length
            : 0;
    }
    catch { cachesReadable = false; }

    if (isJson || (fmt != null && fmt.Equals("json", StringComparison.OrdinalIgnoreCase)))
    {
        // Structured JSON output matching Node.js format
        var checks = new JsonArray();

        void AddCheck(string name, string status, string message)
        {
            var check = new JsonObject
            {
                ["name"] = name,
                ["status"] = status,
                ["message"] = message,
            };
            checks.Add((JsonNode)check);
        }

        AddCheck("runtime", "ok", "dotnet (NativeAOT)");
        AddCheck("clr_version", "ok", Environment.Version.ToString());
        AddCheck("os", "ok", Environment.OSVersion.ToString());
        AddCheck("config_directory", configExists ? "ok" : "warn", configExists ? configDir : $"{configDir} (not found)");
        AddCheck("database", dbExists ? "ok" : "warn", dbExists ? "exists" : "not found");
        AddCheck("accounts", accountsReadable ? "ok" : "warn",
            accountsReadable ? $"{accountCount} configured" : "unable to read");
        AddCheck("default_account", defaultAccount != null ? "ok" : "warn",
            defaultAccount ?? "(none)");
        AddCheck("token_caches", cachesReadable ? "ok" : "warn",
            cachesReadable ? $"{cacheCount} encrypted cache file(s)" : "unable to check");

        var result = new JsonObject { ["checks"] = checks };
        Console.WriteLine(result.ToJsonString(new System.Text.Json.JsonSerializerOptions { WriteIndented = true }));
    }
    else
    {
        Console.WriteLine("outlook-cli doctor (C# / NativeAOT)");
        Console.WriteLine("─────────────────────────────────────");
        Console.WriteLine($"  Runtime:           dotnet (NativeAOT)");
        Console.WriteLine($"  CLR version:       {Environment.Version}");
        Console.WriteLine($"  OS:                {Environment.OSVersion}");
        Console.WriteLine($"  Config dir:        {configDir}");
        Console.WriteLine($"  Config exists:     {(configExists ? "✓ yes" : "✗ no")}");
        Console.WriteLine($"  Database:          {(dbExists ? "✓ exists" : "✗ not found")}");
        Console.WriteLine($"  Accounts:          {(accountsReadable ? $"{accountCount} configured" : "(unable to read)")}");
        Console.WriteLine($"  Default account:   {(defaultAccount ?? "(none)")}");
        Console.WriteLine($"  Token caches:      {(cachesReadable ? $"{cacheCount} encrypted cache file(s)" : "(unable to check)")}");
        Console.WriteLine("");
        Console.WriteLine("For detailed diagnostics, see: docs/DIAGNOSTICS.md");
    }
});
rootCommand.Subcommands.Add(doctorCommand);

// ═══════════════════════════════════════════════════════════════════════════
// UPGRADE COMMAND — version check stub
// ═══════════════════════════════════════════════════════════════════════════

var upgradeCommand = new Command("upgrade") { Description = "Check for updates to outlook-cli" };
upgradeCommand.SetAction((parseResult) =>
{
    Console.WriteLine("outlook-cli upgrade check");
    Console.WriteLine("─────────────────────────");
    Console.WriteLine("");
    Console.WriteLine("You are using the C# NativeAOT build.");
    Console.WriteLine("To check for updates, rebuild from source:");
    Console.WriteLine("");
    Console.WriteLine("  git pull");
    Console.WriteLine("  dotnet publish src/dotnet -r win-x64 --self-contained /p:PublishAot=true -o publish/win-x64");
    Console.WriteLine("");
    Console.WriteLine("For the Node.js version, run:");
    Console.WriteLine("  npm update -g outlook-cli");
});
rootCommand.Subcommands.Add(upgradeCommand);

// ═══════════════════════════════════════════════════════════════════════════
// WATCH COMMAND — multi-job delta-query based watching with rules engine
// ═══════════════════════════════════════════════════════════════════════════

var watchCommand = new Command("watch", "Watch for email/calendar changes (poll, fast-poll, or webhook)");

var watchModeOption = new Option<string>("--mode") { Description = "Notification mode: poll (default), fast-poll, or webhook", DefaultValueFactory = _ => "poll" };
var watchConfigOption = new Option<string?>("--config") { Description = "Path to watch config JSON file" };
var watchValidateOption = new Option<bool>("--validate") { Description = "Validate config file without running" };
var watchIntervalOption = new Option<int>("--interval") { Description = "Polling interval in seconds (min: 30 for poll, 5 for fast-poll)", DefaultValueFactory = _ => 60 };
var watchJsonlOption = new Option<bool>("--jsonl") { Description = "Emit events as JSONL to stdout" };
var watchNoMailOption = new Option<bool>("--no-mail") { Description = "Skip mail watching (single-account mode)" };
var watchNoCalendarOption = new Option<bool>("--no-calendar") { Description = "Skip calendar watching (single-account mode)" };
var watchFolderOption = new Option<string>("--folder") { Description = "Mail folder to watch (single-account mode)", DefaultValueFactory = _ => "Inbox" };

watchCommand.Options.Add(watchModeOption);
watchCommand.Options.Add(watchConfigOption);
watchCommand.Options.Add(watchValidateOption);
watchCommand.Options.Add(watchIntervalOption);
watchCommand.Options.Add(watchJsonlOption);
watchCommand.Options.Add(watchNoMailOption);
watchCommand.Options.Add(watchNoCalendarOption);
watchCommand.Options.Add(watchFolderOption);

watchCommand.SetAction(async (parseResult) =>
{
    var mode = parseResult.GetValue(watchModeOption) ?? "poll";
    var configPath = parseResult.GetValue(watchConfigOption);
    var validate = parseResult.GetValue(watchValidateOption);
    var interval = parseResult.GetValue(watchIntervalOption);
    var jsonl = parseResult.GetValue(watchJsonlOption);
    var noMail = parseResult.GetValue(watchNoMailOption);
    var noCalendar = parseResult.GetValue(watchNoCalendarOption);
    var folder = parseResult.GetValue(watchFolderOption) ?? "Inbox";
    var acct = parseResult.GetValue(accountOption);
    var asEmail = parseResult.GetValue(asOption);
    var isJson = parseResult.GetValue(jsonOption);
    var fmt = parseResult.GetValue(formatOption);
    var ct = CancellationToken.None;

    // Determine JSONL mode
    if (isJson || fmt == "json") jsonl = true;

    // Validate mode
    if (mode != "poll" && mode != "fast-poll" && mode != "webhook")
    {
        Console.Error.WriteLine($"⚠️  Unknown mode \"{mode}\". Use: poll, fast-poll, or webhook.");
        Environment.ExitCode = 1;
        return;
    }

    if (mode == "webhook")
    {
        Console.Error.WriteLine("⚠️  Webhook mode is not yet implemented in the C# runtime. Use Node.js: outlook-cli watch --mode webhook");
        Environment.ExitCode = 1;
        return;
    }

    if (!string.IsNullOrEmpty(configPath))
    {
        // Config-based multi-job mode
        try
        {
            var config = WatchConfig.Load(configPath);
            if (validate)
            {
                Console.Error.WriteLine($"✅ Watch config is valid ({config.Watches.Count} watch job(s)).");
                return;
            }

            var manager = new WatchManager(config, alias =>
            {
                var (account, resolvedAlias) = AccountManager.ResolveAccount(alias);
                return GraphClient.CreateGraphClient(resolvedAlias, account, null);
            }, jsonl);

            await manager.RunAsync(ct);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"❌ {ex.Message}");
            Environment.ExitCode = 1;
        }
    }
    else
    {
        // Single-account backward-compatible mode
        var isFastPoll = mode == "fast-poll";
        var minInterval = isFastPoll ? 5 : 30;
        if (interval < minInterval)
        {
            Console.Error.WriteLine($"⚠️  Minimum interval for {mode} mode is {minInterval} seconds.");
            Environment.ExitCode = 1;
            return;
        }

        var client = BuildClient(acct, asEmail);
        var store = new DeltaStore(acct ?? AccountManager.ResolveAccount(acct).Alias);
        var delta = new DeltaService(client, store);

        // Adaptive polling state (fast-poll mode)
        const int FastPollMin = 5;
        const double BackoffMultiplier = 1.5;
        var currentInterval = isFastPoll ? FastPollMin : interval;

        var intervalLabel = isFastPoll ? $"{FastPollMin}–{interval}s (adaptive)" : $"{interval}s";
        Console.Error.WriteLine($"Watching in {mode} mode every {intervalLabel} (Ctrl+C to stop)...");

        // Initial sync (suppress output)
        try
        {
            if (!noMail) await delta.SyncMailAsync(folder, ct);
            if (!noCalendar) await delta.SyncCalendarAsync(ct);
        }
        catch (OperationCanceledException) { return; }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ErrorFormatter.FormatText(ex, false));
            Environment.ExitCode = 1;
            return;
        }
        Console.Error.WriteLine("Initial sync complete. Watching for changes...");

        while (!ct.IsCancellationRequested)
        {
            try { await Task.Delay(currentInterval * 1000, ct); }
            catch (OperationCanceledException) { break; }

            var changesDetected = false;

            try
            {
                if (!noMail)
                {
                    var mailResult = await delta.SyncMailAsync(folder, ct);
                    if (mailResult.Changed.Count > 0) changesDetected = true;
                    foreach (var item in mailResult.Changed)
                    {
                        if (jsonl)
                        {
                            using var stream = new MemoryStream();
                            using var writer = new Utf8JsonWriter(stream);
                            writer.WriteStartObject();
                            writer.WriteString("type", "mail.changed");
                            writer.WriteString("timestamp", DateTime.UtcNow.ToString("o"));
                            writer.WritePropertyName("data");
                            item.WriteTo(writer);
                            writer.WriteEndObject();
                            writer.Flush();
                            Console.Out.WriteLine(System.Text.Encoding.UTF8.GetString(stream.ToArray()));
                        }
                        else
                        {
                            var subject = item.TryGetProperty("subject", out var s) ? s.GetString() : "(no subject)";
                            Console.Error.WriteLine($"  📧 {subject}");
                        }
                    }
                }

                if (!noCalendar)
                {
                    var calResult = await delta.SyncCalendarAsync(ct);
                    if (calResult.Changed.Count > 0) changesDetected = true;
                    foreach (var item in calResult.Changed)
                    {
                        if (jsonl)
                        {
                            using var stream = new MemoryStream();
                            using var writer = new Utf8JsonWriter(stream);
                            writer.WriteStartObject();
                            writer.WriteString("type", "calendar.changed");
                            writer.WriteString("timestamp", DateTime.UtcNow.ToString("o"));
                            writer.WritePropertyName("data");
                            item.WriteTo(writer);
                            writer.WriteEndObject();
                            writer.Flush();
                            Console.Out.WriteLine(System.Text.Encoding.UTF8.GetString(stream.ToArray()));
                        }
                        else
                        {
                            var subject = item.TryGetProperty("subject", out var s) ? s.GetString() : "(no subject)";
                            Console.Error.WriteLine($"  📅 {subject}");
                        }
                    }
                }
            }
            catch (OperationCanceledException) { break; }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"  ⚠ Sync error: {ex.Message}");
            }

            // Adaptive polling (fast-poll mode)
            if (isFastPoll)
            {
                currentInterval = changesDetected
                    ? FastPollMin
                    : Math.Min(interval, (int)Math.Round(currentInterval * BackoffMultiplier));
            }
        }

        Console.Error.WriteLine("\nWatch stopped.");
    }
});

rootCommand.Subcommands.Add(watchCommand);
mailCommand.Subcommands.Add(watchCommand);

// ── Helper: resolve a single recipient token, handling "me" keyword ──
static string ResolveRecipientToken(string token, string? accountEmail)
{
    var trimmed = token.Trim();
    if (trimmed.Contains('@')) return trimmed;

    if (trimmed.Equals("me", StringComparison.OrdinalIgnoreCase))
    {
        if (!string.IsNullOrEmpty(accountEmail)) return accountEmail;
        throw new InvalidOperationException(
            "\"me\" cannot be resolved — no email on file for this account. " +
            "Run `outlook-cli auth login` first, or use a full email address.");
    }

    return AliasManager.ResolveAlias(trimmed);
}

// ── Helper: parse --template-vars "name=Jeff,date=Today" into dictionary ──
// WHY: Template variables are passed as a single comma-separated string on the
// CLI because shell quoting makes multiple flag values awkward. We split on
// commas and parse key=value pairs, ignoring malformed entries gracefully.
static Dictionary<string, string> ParseTemplateVars(string? templateVarsValue)
{
    var vars = new Dictionary<string, string>();
    if (string.IsNullOrEmpty(templateVarsValue))
        return vars;

    foreach (var pair in templateVarsValue.Split(','))
    {
        var eqIdx = pair.IndexOf('=');
        if (eqIdx > 0)
        {
            vars[pair[..eqIdx].Trim()] = pair[(eqIdx + 1)..].Trim();
        }
    }
    return vars;
}

// ── Helper: parse comma-separated recipients ──
static JsonArray ParseRecipients(string value, string? accountEmail = null)

{
    var arr = new JsonArray();
    foreach (var token in value.Split(','))
    {
        var resolved = ResolveRecipientToken(token, accountEmail);
        arr.Add((JsonNode)new JsonObject
        {
            ["emailAddress"] = new JsonObject { ["address"] = resolved.Trim() }
        });
    }
    return arr;
}

// ── Run the CLI with global error handling ──
try
{
    var result = await rootCommand.Parse(args).InvokeAsync();

    // System.CommandLine returns 0 from InvokeAsync() even when handlers set
    // Environment.ExitCode = 1.  Respect both to ensure non-zero exit codes
    // propagate to callers (tests, CI, scripts).
    return result != 0 ? result : Environment.ExitCode;
}
catch (OutlookCliException ex)
{
    var verbose = args.Contains("--verbose");
    if (args.Contains("--json"))
        Console.Error.WriteLine(ErrorFormatter.FormatJson(ex));
    else
        Console.Error.WriteLine(ErrorFormatter.FormatText(ex, verbose));
    return 1;
}
catch (HttpRequestException ex)
{
    // Network errors that escaped command-level handlers
    Console.Error.WriteLine($"❌ Network error: {ex.Message}");
    Console.Error.WriteLine("   Fix: Check your internet connection and try again.");
    if (args.Contains("--verbose"))
        Console.Error.WriteLine($"   Stack: {ex.StackTrace}");
    return 2;
}
catch (TaskCanceledException ex) when (!ex.CancellationToken.IsCancellationRequested)
{
    Console.Error.WriteLine("❌ Request timed out.");
    Console.Error.WriteLine("   Fix: Check your internet connection and try again.");
    return 2;
}
catch (OperationCanceledException)
{
    return 0; // Ctrl+C
}
catch (Exception ex)
{
    var verbose = args.Contains("--verbose");
    if (args.Contains("--json") || args.Contains("--format") && args.Contains("json"))
    {
        Console.Error.WriteLine(ErrorFormatter.FormatJson(ex));
    }
    else
    {
        Console.Error.WriteLine($"❌ {ex.Message}");
        if (verbose)
            Console.Error.WriteLine($"   Stack: {ex.StackTrace}");
        else
            Console.Error.WriteLine("   Run with --verbose for more details.");
    }
    return 2;
}
