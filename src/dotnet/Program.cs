/// <summary>
/// Main entry point — central wiring of all subcommands and global options.
///
/// Uses System.CommandLine (2.0.0-beta4) to build the CLI tree.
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
using OutlookCli;
using OutlookCli.Accounts;
using OutlookCli.Auth;
using OutlookCli.Contacts;
using OutlookCli.Errors;
using OutlookCli.Graph;
using OutlookCli.Output;
using OutlookCli.Security;
using OutlookCli.Watch;

// ── Version stamp (staleness detection) ────────────────
VersionInfo.StampVersion();

// ── Global options ──────────────────────────────────────
var accountOption = new Option<string?>(new[] { "--account", "-a" }, "Use specific account (default: default account)");
var asOption = new Option<string?>("--as", "Access another user's mailbox as delegate");
var formatOption = new Option<string?>("--format", "Output format: text, json, markdown, html (default: text)");
var jsonOption = new Option<bool>("--json", "Shorthand for --format json");
var outputOption = new Option<string?>("--output", "Write output to file instead of stdout");
var verboseOption = new Option<bool>("--verbose", "Verbose logging");

var rootCommand = new RootCommand("Cross-platform CLI for Microsoft Outlook via Graph API");
rootCommand.AddGlobalOption(accountOption);
rootCommand.AddGlobalOption(asOption);
rootCommand.AddGlobalOption(formatOption);
rootCommand.AddGlobalOption(jsonOption);
rootCommand.AddGlobalOption(outputOption);
rootCommand.AddGlobalOption(verboseOption);

// ── Helper functions ────────────────────────────────────

/// <summary>Build a Graph client from the global options, resolving account and delegate.</summary>
static GraphClient BuildClient(string? accountAlias, string? asEmail)
{
    var delegateFor = !string.IsNullOrEmpty(asEmail) ? AliasManager.ResolveAlias(asEmail) : null;
    var (account, alias) = AccountManager.ResolveAccount(accountAlias);
    return GraphClient.CreateGraphClient(alias, account, delegateFor);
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

// ════════════════════════════════════════════════════════
//  AUTH COMMANDS
// ════════════════════════════════════════════════════════

var authCommand = new Command("auth", "Authentication management");

// auth login
var loginCommand = new Command("login", "Authenticate with Microsoft (default account)");
var deviceCodeOption = new Option<bool>("--device-code", "Use device code flow (for headless environments)");
var loginTenantOption = new Option<string?>("--tenant", "Azure AD tenant ID (default: \"common\")");
var loginClientIdOption = new Option<string?>("--client-id", "Azure app client ID");
loginCommand.AddOption(deviceCodeOption);
loginCommand.AddOption(loginTenantOption);
loginCommand.AddOption(loginClientIdOption);

loginCommand.SetHandler(async (context) =>
{
    var accountAlias = context.ParseResult.GetValueForOption(accountOption);
    var verbose = context.ParseResult.GetValueForOption(verboseOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var useDeviceCode = context.ParseResult.GetValueForOption(deviceCodeOption);
    var tenantOpt = context.ParseResult.GetValueForOption(loginTenantOption);
    var clientIdOpt = context.ParseResult.GetValueForOption(loginClientIdOption);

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
            context.ExitCode = 1;
            return;
        }

        var msalClient = MsalClientFactory.CreateMsalClient(alias, clientId, tenantId);
        AuthenticationResult result;

        if (useDeviceCode)
        {
            try
            {
                result = await AuthFlows.DeviceCodeLoginAsync(msalClient, verbose);
            }
            catch (AuthorityMismatchException retryEx)
            {
                // Auto-correct authority if pre-flight detected a mismatch
                tenantId = retryEx.CorrectTenant;
                msalClient = MsalClientFactory.CreateMsalClient(alias, clientId, tenantId);
                result = await AuthFlows.DeviceCodeLoginAsync(msalClient, verbose);
            }
        }
        else
        {
            result = await AuthFlows.InteractiveLoginAsync(msalClient);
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
        context.ExitCode = 1;
    }
});
authCommand.AddCommand(loginCommand);

// auth logout
var logoutCommand = new Command("logout", "Clear cached tokens for the current account");
logoutCommand.SetHandler(async (context) =>
{
    var accountAlias = context.ParseResult.GetValueForOption(accountOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);

    var manager = AccountManager.Instance;
    var alias = accountAlias ?? manager.GetDefaultAlias() ?? "default";

    try
    {
        var account = manager.GetAccount(alias);
        if (account == null)
        {
            Console.Error.WriteLine($"No account found with alias: {alias}");
            context.ExitCode = 1;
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
        context.ExitCode = 1;
    }
});
authCommand.AddCommand(logoutCommand);

// auth status
var statusCommand = new Command("status", "Show authentication status");
statusCommand.SetHandler(async (context) =>
{
    var accountAlias = context.ParseResult.GetValueForOption(accountOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);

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
        context.ExitCode = 1;
    }
});
authCommand.AddCommand(statusCommand);
rootCommand.AddCommand(authCommand);

// ════════════════════════════════════════════════════════
//  ACCOUNT COMMANDS
// ════════════════════════════════════════════════════════

var accountCommand = new Command("account", "Multi-account management");

// account add
var addAliasArg = new Argument<string>("alias", "Account alias name");
var addCommand = new Command("add", "Add a new account");
var addClientIdOption = new Option<string?>("--client-id", "Azure app client ID");
var addTenantOption = new Option<string?>("--tenant", "Azure AD tenant ID (default: \"common\")");
addCommand.AddArgument(addAliasArg);
addCommand.AddOption(addClientIdOption);
addCommand.AddOption(addTenantOption);

addCommand.SetHandler((context) =>
{
    var alias = context.ParseResult.GetValueForArgument(addAliasArg);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var clientIdVal = context.ParseResult.GetValueForOption(addClientIdOption)
        ?? Environment.GetEnvironmentVariable("OUTLOOK_CLI_CLIENT_ID");
    var tenantVal = context.ParseResult.GetValueForOption(addTenantOption) ?? "common";

    if (string.IsNullOrEmpty(clientIdVal))
    {
        Console.Error.WriteLine("Error: --client-id is required (or set OUTLOOK_CLI_CLIENT_ID env var)");
        context.ExitCode = 1;
        return;
    }

    var manager = AccountManager.Instance;
    manager.AddAccount(alias, clientIdVal, tenantVal, email: "(not yet authenticated)");

    if (isJson)
    {
        Console.WriteLine(new JsonObject
        {
            ["success"] = true,
            ["alias"] = alias,
            ["clientId"] = clientIdVal,
            ["tenantId"] = tenantVal
        }.ToJsonString(OutlookCliJsonContext.Default.Options));
    }
    else
    {
        Console.WriteLine($"✓ Account \"{alias}\" added. Run `outlook-cli auth login --account {alias}` to authenticate.");
    }
});
accountCommand.AddCommand(addCommand);

// account remove
var removeAliasArg = new Argument<string>("alias", "Account alias to remove");
var removeCommand = new Command("remove", "Remove an account");
removeCommand.AddArgument(removeAliasArg);
removeCommand.SetHandler((context) =>
{
    var alias = context.ParseResult.GetValueForArgument(removeAliasArg);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var manager = AccountManager.Instance;

    if (manager.GetAccount(alias) == null)
    {
        Console.Error.WriteLine($"Account \"{alias}\" not found.");
        context.ExitCode = 1;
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
accountCommand.AddCommand(removeCommand);

// account list
var listAccountsCommand = new Command("list", "List all accounts");
listAccountsCommand.SetHandler((context) =>
{
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var manager = AccountManager.Instance;
    var accounts = manager.ListAccounts();
    var defaultAlias = manager.GetDefaultAlias();

    if (isJson)
    {
        var acctArray = new JsonArray();
        foreach (var acct in accounts)
            acctArray.Add(JsonNode.Parse(JsonSerializer.Serialize(acct, OutlookCliJsonContext.Default.AccountConfig)));
        Console.WriteLine(new JsonObject
        {
            ["accounts"] = acctArray,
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
        Console.WriteLine("Accounts:");
        foreach (var acct in accounts)
        {
            var marker = acct.Alias == defaultAlias ? " (default)" : "";
            Console.WriteLine($"  {acct.Alias}{marker} — {acct.Email} [{acct.TenantId}]");
        }
    }
});
accountCommand.AddCommand(listAccountsCommand);

// account set-default
var setDefaultAliasArg = new Argument<string>("alias", "Account alias to set as default");
var setDefaultCommand = new Command("set-default", "Set the default account");
setDefaultCommand.AddArgument(setDefaultAliasArg);
setDefaultCommand.SetHandler((context) =>
{
    var alias = context.ParseResult.GetValueForArgument(setDefaultAliasArg);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var manager = AccountManager.Instance;

    if (manager.GetAccount(alias) == null)
    {
        Console.Error.WriteLine($"Account \"{alias}\" not found.");
        context.ExitCode = 1;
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
accountCommand.AddCommand(setDefaultCommand);
rootCommand.AddCommand(accountCommand);

// ════════════════════════════════════════════════════════
//  MAIL COMMANDS
// ════════════════════════════════════════════════════════

var mailCommand = new Command("mail", "Email operations");

// mail inbox
var inboxCommand = new Command("inbox", "List inbox messages");
var topOption = new Option<int?>("--top", "Number of messages");
var unreadOption = new Option<bool>("--unread", "Show unread only");
var folderOption = new Option<string?>("--folder", "Folder name (default: Inbox)");
inboxCommand.AddOption(topOption);
inboxCommand.AddOption(unreadOption);
inboxCommand.AddOption(folderOption);

inboxCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var top = context.ParseResult.GetValueForOption(topOption) ?? 25;
    var unread = context.ParseResult.GetValueForOption(unreadOption);
    var folder = context.ParseResult.GetValueForOption(folderOption) ?? "Inbox";

    try
    {
        var client = BuildClient(acct, asEmail);
        var messages = await MailService.ListMessagesAsync(client, folder, top, unread);
        if (messages.HasValue) LastResults.SaveResultIds(messages.Value);
        await RenderOutput(messages, "mailList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(inboxCommand);

// mail read
var readMsgIdArg = new Argument<string?>("messageId", () => null!, "Message ID to read");
var readCommand = new Command("read", "Read a message");
var plainOption = new Option<bool>("--plain", "Request plain text body");
readCommand.AddArgument(readMsgIdArg);
readCommand.AddOption(plainOption);

readCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var msgId = LastResults.ResolveId(context.ParseResult.GetValueForArgument(readMsgIdArg));
    var plain = context.ParseResult.GetValueForOption(plainOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var message = await MailService.GetMessageAsync(client, msgId, plain);
        await RenderOutput(message, "mailDetail", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(readCommand);

// mail search
var searchQueryArg = new Argument<string?>("query", () => null!, "Search query (KQL)");
var searchCommand = new Command("search", "Search messages");
var searchTopOption = new Option<int?>("--top", "Number of results");
searchCommand.AddArgument(searchQueryArg);
searchCommand.AddOption(searchTopOption);

searchCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var query = context.ParseResult.GetValueForArgument(searchQueryArg);
    var top = context.ParseResult.GetValueForOption(searchTopOption) ?? 25;

    if (string.IsNullOrEmpty(query))
    {
        Console.Error.WriteLine("Error: query is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var messages = await MailService.SearchMessagesAsync(client, query, top);
        if (messages.HasValue) LastResults.SaveResultIds(messages.Value);
        await RenderOutput(messages, "mailList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(searchCommand);

// mail folders
var foldersCommand = new Command("folders", "List mail folders");
foldersCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);

    try
    {
        var client = BuildClient(acct, asEmail);
        var folders = await MailService.ListFoldersAsync(client);
        await RenderOutput(folders, "folderList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(foldersCommand);

// mail draft
var draftCommand = new Command("draft", "Create a draft email");
var draftToOption = new Option<string?>("--to", "Recipient email(s), comma-separated");
var draftSubjectOption = new Option<string?>("--subject", "Email subject");
var draftBodyOption = new Option<string?>("--body", "Email body text");
var draftBodyFileOption = new Option<string?>("--body-file", "Read body from file (text or HTML)");
var draftBodyTypeOption = new Option<string>("--body-content-type", () => "Text", "Body content type: Text or HTML");
var draftCcOption = new Option<string?>("--cc", "CC recipients (comma-separated)");
var draftBccOption = new Option<string?>("--bcc", "BCC recipients (comma-separated)");
var draftImportanceOption = new Option<string>("--importance", () => "normal", "Importance: low, normal, high");
var yesOption = new Option<bool>("--yes", "Skip confirmation");
draftCommand.AddOption(draftToOption);
draftCommand.AddOption(draftSubjectOption);
draftCommand.AddOption(draftBodyOption);
draftCommand.AddOption(draftBodyFileOption);
draftCommand.AddOption(draftBodyTypeOption);
draftCommand.AddOption(draftCcOption);
draftCommand.AddOption(draftBccOption);
draftCommand.AddOption(draftImportanceOption);
draftCommand.AddOption(yesOption);

draftCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var to = context.ParseResult.GetValueForOption(draftToOption);
    var subject = context.ParseResult.GetValueForOption(draftSubjectOption);
    var body = context.ParseResult.GetValueForOption(draftBodyOption);
    var bodyFile = context.ParseResult.GetValueForOption(draftBodyFileOption);
    var bodyContentType = context.ParseResult.GetValueForOption(draftBodyTypeOption);
    var cc = context.ParseResult.GetValueForOption(draftCcOption);
    var bcc = context.ParseResult.GetValueForOption(draftBccOption);
    var importance = context.ParseResult.GetValueForOption(draftImportanceOption);
    var yes = context.ParseResult.GetValueForOption(yesOption);

    if (string.IsNullOrEmpty(to))
    {
        Console.Error.WriteLine("Error: --to is required");
        context.ExitCode = 1;
        return;
    }
    if (string.IsNullOrEmpty(subject))
    {
        Console.Error.WriteLine("Error: --subject is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);

        // Resolve body content
        var bodyContent = body ?? "";
        if (!string.IsNullOrEmpty(bodyFile) && File.Exists(bodyFile))
        {
            bodyContent = await File.ReadAllTextAsync(bodyFile);
            if (bodyFile.EndsWith(".html", StringComparison.OrdinalIgnoreCase) ||
                bodyFile.EndsWith(".htm", StringComparison.OrdinalIgnoreCase))
                bodyContentType = "HTML";
        }

        // Parse recipients
        var toRecipients = ParseRecipients(to);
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
            draft["ccRecipients"] = ParseRecipients(cc);
        if (!string.IsNullOrEmpty(bcc))
            draft["bccRecipients"] = ParseRecipients(bcc);

        var result = await MailService.CreateDraftAsync(client, draft.ToJsonString());
        await RenderOutput(result, "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(draftCommand);

// mail reply
var replyMsgIdArg = new Argument<string?>("messageId", () => null!, "Message ID to reply to");
var replyCommand = new Command("reply", "Create a reply draft");
var replyBodyOption = new Option<string?>("--body", "Reply body text");
var replyBodyFileOption = new Option<string?>("--body-file", "Read body from file (text or HTML)");
var replyBodyTypeOption = new Option<string>("--body-content-type", () => "Text", "Body content type: Text or HTML");
var replyAllOption = new Option<bool>("--all", "Reply to all recipients");
var replyYesOption = new Option<bool>("--yes", "Skip confirmation");
replyCommand.AddArgument(replyMsgIdArg);
replyCommand.AddOption(replyBodyOption);
replyCommand.AddOption(replyBodyFileOption);
replyCommand.AddOption(replyBodyTypeOption);
replyCommand.AddOption(replyAllOption);
replyCommand.AddOption(replyYesOption);

replyCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var msgId = LastResults.ResolveId(context.ParseResult.GetValueForArgument(replyMsgIdArg));
    var body = context.ParseResult.GetValueForOption(replyBodyOption);
    var bodyFile = context.ParseResult.GetValueForOption(replyBodyFileOption);
    var bodyContentType = context.ParseResult.GetValueForOption(replyBodyTypeOption);
    var replyAll = context.ParseResult.GetValueForOption(replyAllOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);

        var bodyContent = body ?? "";
        if (!string.IsNullOrEmpty(bodyFile) && File.Exists(bodyFile))
        {
            bodyContent = await File.ReadAllTextAsync(bodyFile);
            if (bodyFile.EndsWith(".html", StringComparison.OrdinalIgnoreCase))
                bodyContentType = "HTML";
        }

        var result = await MailService.CreateReplyDraftAsync(client, msgId, bodyContent, bodyContentType ?? "Text", replyAll);
        await RenderOutput(result, "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(replyCommand);

// mail forward
var fwdMsgIdArg = new Argument<string?>("messageId", () => null!, "Message ID to forward");
var forwardCommand = new Command("forward", "Create a forward draft");
var fwdToOption = new Option<string?>("--to", "Forward to address(es), comma-separated");
var fwdCommentOption = new Option<string?>("--comment", "Add a comment");
var fwdBodyFileOption = new Option<string?>("--body-file", "Read comment from file");
var fwdYesOption = new Option<bool>("--yes", "Skip confirmation");
forwardCommand.AddArgument(fwdMsgIdArg);
forwardCommand.AddOption(fwdToOption);
forwardCommand.AddOption(fwdCommentOption);
forwardCommand.AddOption(fwdBodyFileOption);
forwardCommand.AddOption(fwdYesOption);

forwardCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var msgId = LastResults.ResolveId(context.ParseResult.GetValueForArgument(fwdMsgIdArg));
    var to = context.ParseResult.GetValueForOption(fwdToOption);
    var comment = context.ParseResult.GetValueForOption(fwdCommentOption) ?? "";
    var bodyFile = context.ParseResult.GetValueForOption(fwdBodyFileOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        context.ExitCode = 1;
        return;
    }
    if (string.IsNullOrEmpty(to))
    {
        Console.Error.WriteLine("Error: --to is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);

        if (!string.IsNullOrEmpty(bodyFile) && File.Exists(bodyFile))
            comment = await File.ReadAllTextAsync(bodyFile);

        var resolvedTo = AliasManager.ResolveRecipients(to);
        var result = await MailService.CreateForwardDraftAsync(client, msgId, resolvedTo, comment);
        await RenderOutput(result, "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(forwardCommand);

// mail move
var moveMsgIdArg = new Argument<string?>("messageId", () => null!, "Message ID to move");
var moveCommand = new Command("move", "Move a message to a folder");
var moveFolderOption = new Option<string?>("--folder", "Destination folder name or ID");
var moveYesOption = new Option<bool>("--yes", "Skip confirmation");
moveCommand.AddArgument(moveMsgIdArg);
moveCommand.AddOption(moveFolderOption);
moveCommand.AddOption(moveYesOption);

moveCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var msgId = LastResults.ResolveId(context.ParseResult.GetValueForArgument(moveMsgIdArg));
    var folder = context.ParseResult.GetValueForOption(moveFolderOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        context.ExitCode = 1;
        return;
    }
    if (string.IsNullOrEmpty(folder))
    {
        Console.Error.WriteLine("Error: --folder is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var result = await MailService.MoveMessageAsync(client, msgId, folder);
        await RenderOutput(result, "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(moveCommand);

// mail flag
var flagMsgIdArg = new Argument<string?>("messageId", () => null!, "Message ID to flag");
var flagCommand = new Command("flag", "Flag or unflag a message");
var unflagOption = new Option<bool>("--unflag", "Remove flag");
flagCommand.AddArgument(flagMsgIdArg);
flagCommand.AddOption(unflagOption);

flagCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var msgId = LastResults.ResolveId(context.ParseResult.GetValueForArgument(flagMsgIdArg));
    var unflag = context.ParseResult.GetValueForOption(unflagOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var flagged = !unflag;
        await MailService.FlagMessageAsync(client, msgId, flagged);
        await RenderOutput(ToJsonElement(new SuccessResponse(true, MessageId: msgId, Flagged: flagged), OutlookCliJsonContext.Default.SuccessResponse), "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(flagCommand);

// mail mark-read
var markReadMsgIdArg = new Argument<string?>("messageId", () => null!, "Message ID to mark");
var markReadCommand = new Command("mark-read", "Mark a message as read or unread");
var markUnreadOption = new Option<bool>("--unread", "Mark as unread instead");
markReadCommand.AddArgument(markReadMsgIdArg);
markReadCommand.AddOption(markUnreadOption);

markReadCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var msgId = LastResults.ResolveId(context.ParseResult.GetValueForArgument(markReadMsgIdArg));
    var markUnread = context.ParseResult.GetValueForOption(markUnreadOption);

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var isRead = !markUnread;
        await MailService.MarkReadAsync(client, msgId, isRead);
        await RenderOutput(ToJsonElement(new SuccessResponse(true, MessageId: msgId, IsRead: isRead), OutlookCliJsonContext.Default.SuccessResponse), "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(markReadCommand);

// mail send
var sendMsgIdArg = new Argument<string?>("messageId", () => null!, "Draft message ID to send");
var sendCommand = new Command("send", "Send an existing draft");
var sendYesOption = new Option<bool>("--yes", "Skip confirmation");
sendCommand.AddArgument(sendMsgIdArg);
sendCommand.AddOption(sendYesOption);

sendCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var msgId = LastResults.ResolveId(context.ParseResult.GetValueForArgument(sendMsgIdArg));

    if (string.IsNullOrEmpty(msgId))
    {
        Console.Error.WriteLine("Error: messageId is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        await MailService.SendDraftAsync(client, msgId);
        await RenderOutput(NodeToElement(new JsonObject { ["success"] = true, ["messageId"] = msgId, ["sent"] = true }), "generic", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
mailCommand.AddCommand(sendCommand);
rootCommand.AddCommand(mailCommand);

// ════════════════════════════════════════════════════════
//  CALENDAR COMMANDS
// ════════════════════════════════════════════════════════

var calendarCommand = new Command("calendar", "Calendar operations");

// Shared calendar options
var timezoneOption = new Option<string?>("--timezone", "Timezone (e.g. America/Los_Angeles)");

// calendar today
var todayCommand = new Command("today", "Show today's events");
todayCommand.AddOption(timezoneOption);

todayCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var tz = context.ParseResult.GetValueForOption(timezoneOption);

    try
    {
        var client = BuildClient(acct, asEmail);
        var events = await CalendarService.GetTodayEventsAsync(client, tz);
        await RenderOutput(events, "eventList", fmt, isJson, outFile, "Today");
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
calendarCommand.AddCommand(todayCommand);

// calendar week
var weekCommand = new Command("week", "Show this week's events");
var weekTzOption = new Option<string?>("--timezone", "Timezone");
weekCommand.AddOption(weekTzOption);

weekCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var tz = context.ParseResult.GetValueForOption(weekTzOption);

    try
    {
        var client = BuildClient(acct, asEmail);
        var events = await CalendarService.GetWeekEventsAsync(client, tz);
        await RenderOutput(events, "eventList", fmt, isJson, outFile, "This Week");
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
calendarCommand.AddCommand(weekCommand);

// calendar range
var rangeCommand = new Command("range", "Show events in a date range");
var rangeStartOption = new Option<string?>("--start", "Start date (ISO 8601)");
var rangeEndOption = new Option<string?>("--end", "End date (ISO 8601)");
var rangeTzOption = new Option<string?>("--timezone", "Timezone");
rangeCommand.AddOption(rangeStartOption);
rangeCommand.AddOption(rangeEndOption);
rangeCommand.AddOption(rangeTzOption);

rangeCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var start = context.ParseResult.GetValueForOption(rangeStartOption);
    var end = context.ParseResult.GetValueForOption(rangeEndOption);
    var tz = context.ParseResult.GetValueForOption(rangeTzOption);

    if (string.IsNullOrEmpty(start) || string.IsNullOrEmpty(end))
    {
        Console.Error.WriteLine("Error: --start and --end are required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var events = await CalendarService.GetEventsInRangeAsync(client, start, end, tz);
        await RenderOutput(events, "eventList", fmt, isJson, outFile, $"{start} to {end}");
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
calendarCommand.AddCommand(rangeCommand);

// calendar view
var viewEventIdArg = new Argument<string?>("eventId", () => null!, "Event ID to view");
var viewCalCommand = new Command("view", "View event details");
viewCalCommand.AddArgument(viewEventIdArg);

viewCalCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var eventId = context.ParseResult.GetValueForArgument(viewEventIdArg);

    if (string.IsNullOrEmpty(eventId))
    {
        Console.Error.WriteLine("Error: eventId is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var evt = await CalendarService.GetEventAsync(client, eventId);
        await RenderOutput(evt, "eventDetail", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
calendarCommand.AddCommand(viewCalCommand);

// calendar list-calendars
var listCalendarsCommand = new Command("list-calendars", "List all calendars");
listCalendarsCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);

    try
    {
        var client = BuildClient(acct, asEmail);
        var calendars = await CalendarService.ListCalendarsAsync(client);
        await RenderOutput(calendars, "calendarList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
calendarCommand.AddCommand(listCalendarsCommand);

// calendar create
var createEventCommand = new Command("create", "Create a calendar event");
var createSubjectOption = new Option<string?>("--subject", "Event subject");
var createStartOption = new Option<string?>("--start", "Start date/time (ISO 8601)");
var createEndOption = new Option<string?>("--end", "End date/time (ISO 8601)");
var createTzOption = new Option<string?>("--timezone", "Timezone");
var createBodyOption = new Option<string?>("--body", "Event body/description");
var createBodyFileOption = new Option<string?>("--body-file", "Read body from file (text or HTML)");
var createBodyTypeOption = new Option<string>("--body-content-type", () => "Text", "Body content type: Text or HTML");
var createLocationOption = new Option<string?>("--location", "Event location");
var createAttendeesOption = new Option<string?>("--attendees", "Attendee emails (comma-separated)");
var createYesOption = new Option<bool>("--yes", "Skip confirmation");
createEventCommand.AddOption(createSubjectOption);
createEventCommand.AddOption(createStartOption);
createEventCommand.AddOption(createEndOption);
createEventCommand.AddOption(createTzOption);
createEventCommand.AddOption(createBodyOption);
createEventCommand.AddOption(createBodyFileOption);
createEventCommand.AddOption(createBodyTypeOption);
createEventCommand.AddOption(createLocationOption);
createEventCommand.AddOption(createAttendeesOption);
createEventCommand.AddOption(createYesOption);

createEventCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var subject = context.ParseResult.GetValueForOption(createSubjectOption);
    var start = context.ParseResult.GetValueForOption(createStartOption);
    var end = context.ParseResult.GetValueForOption(createEndOption);
    var tz = context.ParseResult.GetValueForOption(createTzOption) ?? TimeZoneInfo.Local.Id;
    var body = context.ParseResult.GetValueForOption(createBodyOption);
    var bodyFile = context.ParseResult.GetValueForOption(createBodyFileOption);
    var bodyContentType = context.ParseResult.GetValueForOption(createBodyTypeOption);
    var location = context.ParseResult.GetValueForOption(createLocationOption);
    var attendees = context.ParseResult.GetValueForOption(createAttendeesOption);

    if (string.IsNullOrEmpty(subject))
    {
        Console.Error.WriteLine("Error: --subject is required");
        context.ExitCode = 1;
        return;
    }
    if (string.IsNullOrEmpty(start) || string.IsNullOrEmpty(end))
    {
        Console.Error.WriteLine("Error: --start and --end are required");
        context.ExitCode = 1;
        return;
    }

    try
    {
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
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
calendarCommand.AddCommand(createEventCommand);
rootCommand.AddCommand(calendarCommand);

// ════════════════════════════════════════════════════════
//  CONTACTS COMMANDS
// ════════════════════════════════════════════════════════

var contactsCommand = new Command("contacts", "Contacts and aliases");

// contacts search
var contactSearchQueryArg = new Argument<string?>("query", () => null!, "Search query");
var contactSearchCommand = new Command("search", "Search contacts and global address list");
var contactTopOption = new Option<int?>("--top", "Number of results");
contactSearchCommand.AddArgument(contactSearchQueryArg);
contactSearchCommand.AddOption(contactTopOption);

contactSearchCommand.SetHandler(async (context) =>
{
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var query = context.ParseResult.GetValueForArgument(contactSearchQueryArg);
    var top = context.ParseResult.GetValueForOption(contactTopOption) ?? 25;

    if (string.IsNullOrEmpty(query))
    {
        Console.Error.WriteLine("Error: query is required");
        context.ExitCode = 1;
        return;
    }

    try
    {
        var client = BuildClient(acct, asEmail);
        var results = await ContactsService.SearchContactsAsync(client, query, top);

        // Convert List<JsonElement> to a JSON array for output
        var jsonArray = JsonSerializer.Serialize(results, OutlookCliJsonContext.Default.ListJsonElement);
        var arrayElement = JsonDocument.Parse(jsonArray).RootElement;
        await RenderOutput(arrayElement, "contactList", fmt, isJson, outFile);
    }
    catch (Exception ex) { Console.Error.WriteLine(ErrorFormatter.FormatText(ex, context.ParseResult.GetValueForOption(verboseOption))); context.ExitCode = 1; }
});
contactsCommand.AddCommand(contactSearchCommand);

// contacts alias
var aliasCommand = new Command("alias", "Manage contact aliases (local shortcuts for email addresses)");

// alias set
var aliasNameArg = new Argument<string>("name", "Alias name (e.g., \"fred\")");
var aliasEmailArg = new Argument<string>("email", "Email address");
var aliasSetCommand = new Command("set", "Create or update an alias (e.g. \"fred\" → \"freddie@outlook.com\")");
aliasSetCommand.AddArgument(aliasNameArg);
aliasSetCommand.AddArgument(aliasEmailArg);

aliasSetCommand.SetHandler(async (context) =>
{
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var name = context.ParseResult.GetValueForArgument(aliasNameArg);
    var email = context.ParseResult.GetValueForArgument(aliasEmailArg);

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
        context.ExitCode = 1;
    }
});
aliasCommand.AddCommand(aliasSetCommand);

// alias remove
var aliasRemoveNameArg = new Argument<string>("name", "Alias name to remove");
var aliasRemoveCommand = new Command("remove", "Remove an alias");
aliasRemoveCommand.AddArgument(aliasRemoveNameArg);

aliasRemoveCommand.SetHandler(async (context) =>
{
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);
    var name = context.ParseResult.GetValueForArgument(aliasRemoveNameArg);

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
        context.ExitCode = 1;
    }
});
aliasCommand.AddCommand(aliasRemoveCommand);

// alias list
var aliasListCommand = new Command("list", "List all aliases");
aliasListCommand.SetHandler(async (context) =>
{
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var outFile = context.ParseResult.GetValueForOption(outputOption);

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
aliasCommand.AddCommand(aliasListCommand);

contactsCommand.AddCommand(aliasCommand);
rootCommand.AddCommand(contactsCommand);

// ═══════════════════════════════════════════════════════════════════════════
// WATCH COMMAND — multi-job delta-query based watching with rules engine
// ═══════════════════════════════════════════════════════════════════════════

var watchCommand = new Command("watch", "Watch for email/calendar changes (poll, fast-poll, or webhook)");

var watchModeOption = new Option<string>("--mode", () => "poll", "Notification mode: poll (default), fast-poll, or webhook");
var watchConfigOption = new Option<string?>("--config", "Path to watch config JSON file");
var watchValidateOption = new Option<bool>("--validate", "Validate config file without running");
var watchIntervalOption = new Option<int>("--interval", () => 60, "Polling interval in seconds (min: 30 for poll, 5 for fast-poll)");
var watchJsonlOption = new Option<bool>("--jsonl", "Emit events as JSONL to stdout");
var watchNoMailOption = new Option<bool>("--no-mail", "Skip mail watching (single-account mode)");
var watchNoCalendarOption = new Option<bool>("--no-calendar", "Skip calendar watching (single-account mode)");
var watchFolderOption = new Option<string>("--folder", () => "Inbox", "Mail folder to watch (single-account mode)");

watchCommand.AddOption(watchModeOption);
watchCommand.AddOption(watchConfigOption);
watchCommand.AddOption(watchValidateOption);
watchCommand.AddOption(watchIntervalOption);
watchCommand.AddOption(watchJsonlOption);
watchCommand.AddOption(watchNoMailOption);
watchCommand.AddOption(watchNoCalendarOption);
watchCommand.AddOption(watchFolderOption);

watchCommand.SetHandler(async (context) =>
{
    var mode = context.ParseResult.GetValueForOption(watchModeOption) ?? "poll";
    var configPath = context.ParseResult.GetValueForOption(watchConfigOption);
    var validate = context.ParseResult.GetValueForOption(watchValidateOption);
    var interval = context.ParseResult.GetValueForOption(watchIntervalOption);
    var jsonl = context.ParseResult.GetValueForOption(watchJsonlOption);
    var noMail = context.ParseResult.GetValueForOption(watchNoMailOption);
    var noCalendar = context.ParseResult.GetValueForOption(watchNoCalendarOption);
    var folder = context.ParseResult.GetValueForOption(watchFolderOption) ?? "Inbox";
    var acct = context.ParseResult.GetValueForOption(accountOption);
    var asEmail = context.ParseResult.GetValueForOption(asOption);
    var isJson = context.ParseResult.GetValueForOption(jsonOption);
    var fmt = context.ParseResult.GetValueForOption(formatOption);
    var ct = context.GetCancellationToken();

    // Determine JSONL mode
    if (isJson || fmt == "json") jsonl = true;

    // Validate mode
    if (mode != "poll" && mode != "fast-poll" && mode != "webhook")
    {
        Console.Error.WriteLine($"⚠️  Unknown mode \"{mode}\". Use: poll, fast-poll, or webhook.");
        context.ExitCode = 1;
        return;
    }

    if (mode == "webhook")
    {
        Console.Error.WriteLine("⚠️  Webhook mode is not yet implemented in the C# runtime. Use Node.js: outlook-cli watch --mode webhook");
        context.ExitCode = 1;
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
            context.ExitCode = 1;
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
            context.ExitCode = 1;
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
            context.ExitCode = 1;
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

rootCommand.AddCommand(watchCommand);
mailCommand.AddCommand(watchCommand);

// ── Helper: parse comma-separated recipients ──
static JsonArray ParseRecipients(string value)
{
    var resolved = AliasManager.ResolveRecipients(value);
    var arr = new JsonArray();
    foreach (var addr in resolved.Split(','))
    {
        arr.Add((JsonNode)new JsonObject
        {
            ["emailAddress"] = new JsonObject { ["address"] = addr.Trim() }
        });
    }
    return arr;
}

// ── Run the CLI with global error handling ──
try
{
    return await rootCommand.InvokeAsync(args);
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
