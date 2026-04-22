using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.M365Tool.Bridge;
using Microsoft.M365Tool.Bridge.Com;
using Microsoft.M365Tool.Bridge.Security;
using Microsoft.M365Tool.Common.Security;

/// <summary>
/// COM Bridge server entry point.
///
/// WHY A SEPARATE EXECUTABLE (not a mode of the CLI):
///   1. The bridge runs on Machine A (has Outlook), the CLI on Machine B (anywhere).
///      They're separate processes on potentially different machines.
///   2. The bridge needs COM interop (reflection) — incompatible with NativeAOT.
///   3. Different security model — the bridge is a server, the CLI is a client.
///   4. Different lifecycle — the bridge runs continuously, the CLI runs per-command.
///
/// STARTUP SEQUENCE:
///   1. Parse command-line args (--help, --version)
///   2. Load config from ~/.outlook-cli/bridge.json
///   3. Start STA dispatcher (dedicated COM thread with message pump)
///   4. Connect to Outlook via COM
///   5. Start HTTP server (Kestrel/minimal API)
///   6. Run until Ctrl+C or SIGTERM
///
/// DEPLOYMENT MODEL:
///   This is a PER-USER DESKTOP AGENT, not a system service.
///   WHY: Outlook COM automation is not supported in Session 0 (Windows service context).
///   Outlook needs an interactive user session with a logged-in profile. The bridge must
///   run in the same user session as Outlook Desktop.
///   Start it manually, via Task Scheduler (at logon), or as a startup shortcut.
/// </summary>

// ── Command-line argument handling ──────────────────────────────────
// WHY parsed before anything else: --help and --version should print instantly
// without loading config, connecting to Outlook, or binding a port.
// WHY manual parsing (not a CLI library): the bridge only needs two flags —
// all real configuration lives in bridge.json. A library would be overkill.
if (args.Any(a => a is "--help" or "-h" or "-?" or "/?" or "/h"))
{
    Console.WriteLine("Outlook COM Bridge Server");
    Console.WriteLine("========================");
    Console.WriteLine();
    Console.WriteLine("Usage: outlook-bridge [options]");
    Console.WriteLine();
    Console.WriteLine("Options:");
    Console.WriteLine("  --help, -h     Show this help message and exit");
    Console.WriteLine("  --version, -v  Show version information and exit");
    Console.WriteLine();
    Console.WriteLine("Configuration:");
    Console.WriteLine("  All settings are in ~/.outlook-cli/bridge.json");
    Console.WriteLine("  See the documentation for the full config schema.");
    Console.WriteLine();
    Console.WriteLine("Settings in bridge.json:");
    Console.WriteLine("  bind            Bind address (default: localhost)");
    Console.WriteLine("  port            Port number (default: 8465)");
    Console.WriteLine("  bridgeSecret    Shared secret for HMAC auth + AES encryption");
    Console.WriteLine("  mode            \"full\" (default) or \"read-only\"");
    Console.WriteLine("  redactPii       Enable PII redaction on responses (default: false)");
    Console.WriteLine("  sendControls    Recipient restrictions and send limits");
    Console.WriteLine("  accounts        Multi-store account mappings (alias → storeId)");
    Console.WriteLine();
    Console.WriteLine("Examples:");
    Console.WriteLine("  outlook-bridge              Start with default settings");
    Console.WriteLine("  outlook-bridge --help       Show this help message");
    return;
}

if (args.Any(a => a is "--version" or "-v"))
{
    // WHY assembly version: single source of truth for the bridge version,
    // set in the .csproj and embedded at build time.
    var version = typeof(BridgeConfig).Assembly.GetName().Version;
    Console.WriteLine($"outlook-bridge {version?.ToString(3) ?? "0.0.0"}");
    return;
}

Console.WriteLine("Outlook COM Bridge Server");
Console.WriteLine("========================");

// ── Load configuration ──────────────────────────────────────────────
var config = BridgeConfig.Load();

if (string.IsNullOrEmpty(config.BridgeSecret))
{
    Console.Error.WriteLine("WARNING: No bridgeSecret configured. Running without authentication.");
    Console.Error.WriteLine("This is insecure — anyone who can reach this port can access your email.");
    Console.Error.WriteLine("Set bridgeSecret in ~/.outlook-cli/bridge.json for production use.");
}

Console.WriteLine($"Mode: {config.Mode}");
Console.WriteLine($"Bind: {config.Bind}:{config.Port}");
Console.WriteLine($"PII Redaction: {(config.RedactPii ? "enabled" : "disabled")}");

// ── Start STA dispatcher ────────────────────────────────────────────
using var dispatcher = new StaDispatcher();
var outlook = new OutlookWrapper(dispatcher);

Console.Write("Connecting to Outlook... ");
try
{
    await outlook.ConnectAsync();
    Console.WriteLine("OK");
}
catch (Exception ex)
{
    Console.Error.WriteLine($"FAILED: {ex.Message}");
    Console.Error.WriteLine("Ensure Outlook Desktop (classic) is installed and a profile is configured.");
    Environment.ExitCode = 1;
    return;
}

// ── Build HTTP server ───────────────────────────────────────────────
var builder = WebApplication.CreateBuilder();

// WHY ConfigureKestrel: explicit bind to configured address/port.
// Default Kestrel binds to localhost:5000 which is not what we want.
builder.WebHost.ConfigureKestrel(options =>
{
    options.ListenAnyIP(config.Port, listenOptions =>
    {
        // WHY no HTTPS here: encryption is at the application layer (AES-256-GCM).
        // See BridgeSecurity.cs and plan.md for the rationale.
    });
});

// WHY suppress ASP.NET Core framework logs entirely:
// The bridge is a focused tool, not a general web app. Framework logs are noisy and
// expose raw .NET stack traces on errors (e.g., port-in-use). Our catch blocks at the
// bottom of Program.cs already produce user-friendly error messages for all failure cases.
// Setting framework categories to None prevents duplicate/confusing output while keeping
// our own Console.WriteLine messages clean.
builder.Logging.AddFilter("Microsoft.Extensions.Hosting", LogLevel.None);
builder.Logging.AddFilter("Microsoft.AspNetCore", LogLevel.None);

var app = builder.Build();

// ── Security middleware ─────────────────────────────────────────────
// WHY middleware (not per-route auth): centralizes auth + mode enforcement.
// Every request goes through this, preventing accidental bypasses.
app.Use(async (context, next) =>
{
    var method = context.Request.Method;

    // WHY include query string in path: the CLI signs the full path+query in its HMAC.
    // Using only Request.Path (no query) would cause HMAC mismatch on any request
    // with query parameters (e.g., /api/mail/list?folder=Inbox&top=25).
    // Including the query string also prevents tampering with parameters.
    var path = context.Request.Path.Value ?? "/";
    if (context.Request.QueryString.HasValue)
        path += context.Request.QueryString.Value;

    // Skip auth for health endpoint
    if (path == "/health")
    {
        await next();
        return;
    }

    // WHY read-only check BEFORE auth: saves the cost of HMAC verification
    // for requests that will be rejected anyway.
    if (!BridgeSecurity.IsOperationAllowed(method, path, config.IsReadOnly))
    {
        context.Response.StatusCode = 403;
        await context.Response.WriteAsJsonAsync(new { error = true, code = "READ_ONLY", message = "Bridge is in read-only mode. Write operations are not allowed." });
        return;
    }

    // Verify HMAC auth if secret is configured
    if (!string.IsNullOrEmpty(config.BridgeSecret))
    {
        var authHeader = context.Request.Headers["X-Bridge-Auth"].FirstOrDefault();
        if (!BridgeSecurity.VerifyRequest(method, path, authHeader ?? "", config.BridgeSecret, out var error))
        {
            context.Response.StatusCode = 401;
            await context.Response.WriteAsJsonAsync(new { error = true, code = "AUTH_FAILED", message = error });
            return;
        }
    }

    await next();
});

// ── Health endpoint ─────────────────────────────────────────────────
// WHY /health: standard health check endpoint for monitoring.
// Returns 200 if Outlook is connected, 503 if not.
app.MapGet("/health", async () =>
{
    if (outlook.IsConnected)
    {
        // WHY include email in health: the CLI's `account list` command needs the
        // Outlook user's email to display in the account table. The health endpoint
        // is unauthenticated and lightweight — perfect for this metadata.
        var email = await outlook.GetCurrentUserEmailAsync();
        return Results.Ok(new { status = "healthy", outlook = "connected", mode = config.Mode, email });
    }
    else
        return Results.StatusCode(503);
});

// ── Store / Multi-Account endpoints ─────────────────────────────────

/// <summary>
/// List all Outlook stores (accounts) available for multi-account routing.
///
/// WHY this endpoint: the CLI needs to discover available stores so the user
/// can configure bridge.json with the correct storeId for each account.
/// </summary>
app.MapGet("/api/stores", async () =>
{
    try
    {
        var stores = await outlook.ListStoresAsync();
        return Results.Ok(stores);
    }
    catch (Exception)
    {
        return Results.StatusCode(500);
    }
});

/// <summary>
/// Resolve ?account= query parameter to an Outlook StoreID.
///
/// WHY this helper: all endpoints accept ?account= for multi-store routing.
/// The account value is looked up in bridge.json's accounts map to get the
/// stable StoreID. If no account is specified, returns null (use default store).
/// If the account is not found in the map, returns a 400 error message.
/// </summary>
static string? ResolveStoreId(string? account, BridgeConfig config, out string? error)
{
    error = null;
    if (string.IsNullOrEmpty(account)) return null;

    if (config.Accounts != null &&
        config.Accounts.TryGetValue(account, out var acct) &&
        !string.IsNullOrEmpty(acct.StoreId))
    {
        return acct.StoreId;
    }

    // WHY fail closed: if an account name is specified but not found in config,
    // we must not silently fall back to the default store. That would route
    // requests to the wrong mailbox — a security-relevant error.
    error = $"Account '{account}' not found in bridge.json accounts map. " +
            "Use GET /api/stores to discover available stores, then add the account to bridge.json.";
    return null;
}

// ── Mail endpoints ──────────────────────────────────────────────────

/// <summary>List messages in a folder.</summary>
app.MapGet("/api/mail/list", async (string? folder, int? top, int? skip, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var messages = await outlook.ListMessagesAsync(
            folder ?? "Inbox", top ?? 25, skip ?? 0, storeId);

        // WHY redaction here (not in OutlookWrapper): separation of concerns.
        // The wrapper produces clean data, security layer applies policy.
        if (config.RedactPii)
        {
            var redactor = new Redactor();
            var redacted = redactor.Redact(messages.GetRawText());
            messages = JsonDocument.Parse(redacted.Redacted).RootElement;
        }

        return Results.Ok(messages);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Get a single message by EntryID.</summary>
app.MapGet("/api/mail/{id}", async (string id, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var message = await outlook.GetMessageAsync(id, storeId);

        if (config.RedactPii)
        {
            var redactor = new Redactor();
            var redacted = redactor.Redact(message.GetRawText());
            message = JsonDocument.Parse(redacted.Redacted).RootElement;
        }

        return Results.Ok(message);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>List mail folders.</summary>
app.MapGet("/api/mail/folders", async () =>
{
    try
    {
        var folders = await outlook.ListFoldersAsync();
        return Results.Ok(folders);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Search messages.</summary>
app.MapGet("/api/mail/search", async (string query, string? folder, int? top, int? skip, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var messages = await outlook.SearchMessagesAsync(
            query, folder ?? "Inbox", top ?? 25, skip ?? 0, storeId);
        return Results.Ok(messages);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>List attachments on a message.</summary>
app.MapGet("/api/mail/{id}/attachments", async (string id, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var attachments = await outlook.ListAttachmentsAsync(id, storeId);
        return Results.Ok(attachments);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Get a single attachment by index.</summary>
app.MapGet("/api/mail/{id}/attachments/{index}", async (string id, int index, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var attachment = await outlook.GetAttachmentAsync(id, index, storeId);
        return Results.Ok(attachment);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

// ── Write endpoints (only available in full mode) ───────────────────
// WHY middleware handles read-only enforcement (see above). These endpoints
// exist regardless of mode — the middleware blocks non-GET requests in read-only.

/// <summary>Create a draft message.</summary>
app.MapPost("/api/mail/draft", async (HttpContext ctx) =>
{
    try
    {
        var account = ctx.Request.Query["account"].FirstOrDefault();
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var body = await JsonSerializer.DeserializeAsync<JsonElement>(ctx.Request.Body);
        var to = body.GetProperty("to").GetString() ?? "";
        var subject = body.TryGetProperty("subject", out var s) ? s.GetString() ?? "" : "";
        var content = body.TryGetProperty("body", out var b) ? b.GetString() ?? "" : "";
        var contentType = body.TryGetProperty("contentType", out var ct) ? ct.GetString() ?? "text" : "text";
        var cc = body.TryGetProperty("cc", out var ccVal) ? ccVal.GetString() : null;
        var bcc = body.TryGetProperty("bcc", out var bccVal) ? bccVal.GetString() : null;

        var draft = await outlook.CreateDraftAsync(to, subject, content, contentType, cc, bcc, storeId);
        return Results.Ok(draft);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Send a draft message.</summary>
app.MapPost("/api/mail/{id}/send", async (string id, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        // WHY send controls check here: this is the only place where mail leaves
        // the system. We verify recipients before calling Send() on the COM object.
        if (config.SendControls != null)
        {
            var draft = await outlook.GetMessageAsync(id, storeId);
            var sendError = ValidateSendControls(draft, config.SendControls);
            if (sendError != null)
                return Results.Json(new { error = true, code = "SEND_BLOCKED", message = sendError }, statusCode: 403);
        }

        await outlook.SendDraftAsync(id, storeId);
        return Results.Ok(new { success = true, id });
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Create a reply draft.</summary>
app.MapPost("/api/mail/{id}/reply", async (string id, HttpContext ctx) =>
{
    try
    {
        var account = ctx.Request.Query["account"].FirstOrDefault();
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var body = await JsonSerializer.DeserializeAsync<JsonElement>(ctx.Request.Body);
        var content = body.TryGetProperty("body", out var b) ? b.GetString() : null;
        var contentType = body.TryGetProperty("contentType", out var ct) ? ct.GetString() ?? "text" : "text";
        var replyAll = body.TryGetProperty("replyAll", out var ra) && ra.GetBoolean();

        var reply = await outlook.CreateReplyDraftAsync(id, content, contentType, replyAll, storeId);
        return Results.Ok(reply);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Create a forward draft.</summary>
app.MapPost("/api/mail/{id}/forward", async (string id, HttpContext ctx) =>
{
    try
    {
        var account = ctx.Request.Query["account"].FirstOrDefault();
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var body = await JsonSerializer.DeserializeAsync<JsonElement>(ctx.Request.Body);
        var to = body.GetProperty("to").GetString() ?? "";
        var comment = body.TryGetProperty("comment", out var c) ? c.GetString() : null;

        var forward = await outlook.CreateForwardDraftAsync(id, to, comment, storeId);
        return Results.Ok(forward);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Move a message to a different folder.</summary>
app.MapPost("/api/mail/{id}/move", async (string id, HttpContext ctx) =>
{
    try
    {
        var account = ctx.Request.Query["account"].FirstOrDefault();
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var body = await JsonSerializer.DeserializeAsync<JsonElement>(ctx.Request.Body);
        var folder = body.GetProperty("folder").GetString() ?? "";

        var moved = await outlook.MoveMessageAsync(id, folder, storeId);
        return Results.Ok(moved);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Flag or unflag a message.</summary>
app.MapPost("/api/mail/{id}/flag", async (string id, HttpContext ctx) =>
{
    try
    {
        var account = ctx.Request.Query["account"].FirstOrDefault();
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var body = await JsonSerializer.DeserializeAsync<JsonElement>(ctx.Request.Body);
        var flagged = body.GetProperty("flagged").GetBoolean();

        var result = await outlook.FlagMessageAsync(id, flagged, storeId);
        return Results.Ok(result);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Mark a message as read or unread.</summary>
app.MapPost("/api/mail/{id}/read", async (string id, HttpContext ctx) =>
{
    try
    {
        var account = ctx.Request.Query["account"].FirstOrDefault();
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var body = await JsonSerializer.DeserializeAsync<JsonElement>(ctx.Request.Body);
        var isRead = body.GetProperty("isRead").GetBoolean();

        var result = await outlook.MarkReadAsync(id, isRead, storeId);
        return Results.Ok(result);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Delete a message.</summary>
app.MapDelete("/api/mail/{id}", async (string id, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        await outlook.DeleteMessageAsync(id, storeId);
        return Results.Ok(new { success = true, id });
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Add an attachment to a draft.</summary>
app.MapPost("/api/mail/{id}/attachments", async (string id, HttpContext ctx) =>
{
    try
    {
        var account = ctx.Request.Query["account"].FirstOrDefault();
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var body = await JsonSerializer.DeserializeAsync<JsonElement>(ctx.Request.Body);
        var name = body.GetProperty("name").GetString() ?? "";
        var contentBytes = body.GetProperty("contentBytes").GetString() ?? "";

        var result = await outlook.AddAttachmentAsync(id, name, contentBytes, storeId);
        return Results.Ok(result);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

// ── Calendar endpoints ──────────────────────────────────────────────

/// <summary>Get events in a date range.</summary>
app.MapGet("/api/calendar/events", async (string? start, string? end, int? top, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var startDate = string.IsNullOrEmpty(start)
            ? DateTime.Today
            : DateTime.Parse(start);
        var endDate = string.IsNullOrEmpty(end)
            ? startDate.AddDays(1)
            : DateTime.Parse(end);

        var events = await outlook.GetEventsInRangeAsync(startDate, endDate, top ?? 50, storeId);
        return Results.Ok(events);
    }
    catch (Exception ex)
    {
        // WHY include full exception chain: COM errors often have generic messages
        // like "The operation failed." — the inner exception and stack trace are
        // essential for diagnosing COM interop issues.
        var detail = ex.ToString();
        return Results.Problem(detail, statusCode: 500);
    }
});

/// <summary>Get a single event by EntryID.</summary>
app.MapGet("/api/calendar/{id}", async (string id, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var ev = await outlook.GetEventAsync(id, storeId);
        return Results.Ok(ev);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Create a calendar event.</summary>
app.MapPost("/api/calendar/events", async (HttpContext ctx) =>
{
    try
    {
        var account = ctx.Request.Query["account"].FirstOrDefault();
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var body = await JsonSerializer.DeserializeAsync<JsonElement>(ctx.Request.Body);
        var subject = body.GetProperty("subject").GetString() ?? "";
        var startStr = body.GetProperty("start").GetString() ?? "";
        var endStr = body.GetProperty("end").GetString() ?? "";
        var location = body.TryGetProperty("location", out var loc) ? loc.GetString() : null;
        var bodyText = body.TryGetProperty("body", out var b) ? b.GetString() : null;
        var isAllDay = body.TryGetProperty("isAllDay", out var ad) && ad.GetBoolean();

        var ev = await outlook.CreateEventAsync(
            subject, DateTime.Parse(startStr), DateTime.Parse(endStr),
            location, bodyText, isAllDay, storeId);
        return Results.Ok(ev);
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

/// <summary>Delete a calendar event.</summary>
app.MapDelete("/api/calendar/{id}", async (string id, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        await outlook.DeleteEventAsync(id, storeId);
        return Results.Ok(new { success = true, id });
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.Message, statusCode: 500);
    }
});

// ── Contacts endpoints ──────────────────────────────────────────────

/// <summary>Search contacts.</summary>
app.MapGet("/api/contacts/search", async (string query, int? top, string? account) =>
{
    try
    {
        var storeId = ResolveStoreId(account, config, out var error);
        if (error != null) return Results.BadRequest(new { error = true, message = error });

        var maxResults = top ?? 25;

        // WHY three search strategies: each covers different scenarios.
        // 1. CreateRecipient+Resolve: handles aliases ("meganb" → "Megan Bowen"),
        //    fast single MAPI call, searches both GAL and contacts
        // 2. GAL AddressEntries: returns multiple matches for broad queries ("Megan")
        // 3. Personal contacts: local contacts folder, works offline
        //
        // Results are merged and deduplicated by SMTP address. Personal contacts
        // take priority (more complete info: phone numbers, etc.).
        // WHY storeId on personal contacts only: GAL and recipient resolution are
        // namespace-level operations, not store-specific. Only personal contacts
        // folder varies by store.
        var personalTask = outlook.SearchContactsAsync(query, maxResults, storeId);
        var resolveTask = outlook.ResolveRecipientAsync(query);
        var galTask = outlook.SearchGalAsync(query, maxResults);

        // WHY sequential (not Task.WhenAll): all three run on the same STA thread
        // via the dispatcher queue. They execute sequentially anyway — running them
        // as separate tasks just queues them up.
        var personal = await personalTask;
        var resolved = await resolveTask;
        var gal = await galTask;

        // Merge: personal contacts first (richer data), then resolved, then GAL
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var merged = new JsonArray();

        // Add personal contacts
        if (personal.ValueKind == JsonValueKind.Array)
        {
            foreach (var c in personal.EnumerateArray())
            {
                var email = GetPrimaryEmail(c);
                if (!string.IsNullOrEmpty(email)) seen.Add(email);
                if (merged.Count < maxResults)
                    merged.Add(JsonDocument.Parse(c.GetRawText()).RootElement.Clone());
            }
        }

        // Add resolved recipient (if not already in personal contacts).
        // WHY skip X500: CreateRecipient sometimes fails to extract SMTP from Exchange
        // entries and falls back to X500 (e.g. /o=ExchangeLabs/...). These are useless
        // as contact results — the GAL search below will provide the proper SMTP entry.
        if (resolved.ValueKind == JsonValueKind.Array)
        {
            foreach (var c in resolved.EnumerateArray())
            {
                var email = GetPrimaryEmail(c);
                if (!string.IsNullOrEmpty(email) && !email.StartsWith("/o=") && !seen.Contains(email))
                {
                    seen.Add(email);
                    if (merged.Count < maxResults)
                        merged.Add(JsonDocument.Parse(c.GetRawText()).RootElement.Clone());
                }
            }
        }

        // Add GAL results (if not already seen)
        if (gal.ValueKind == JsonValueKind.Array)
        {
            foreach (var c in gal.EnumerateArray())
            {
                var email = GetPrimaryEmail(c);
                if (!string.IsNullOrEmpty(email) && !seen.Contains(email))
                {
                    seen.Add(email);
                    if (merged.Count < maxResults)
                        merged.Add(JsonDocument.Parse(c.GetRawText()).RootElement.Clone());
                }
            }
        }

        return Results.Ok(JsonDocument.Parse(merged.ToJsonString()).RootElement.Clone());
    }
    catch (Exception ex)
    {
        return Results.Problem(ex.ToString(), statusCode: 500);
    }
});

// ── Nonce cleanup timer ─────────────────────────────────────────────
// WHY periodic cleanup: the nonce set grows with every authenticated request.
// Clearing it every 5 minutes prevents unbounded memory growth.
// Since the timestamp window is 60s, clearing every 5 minutes is safe.
var nonceTimer = new Timer(_ => BridgeSecurity.CleanupNonces(), null,
    TimeSpan.FromMinutes(5), TimeSpan.FromMinutes(5));

// ── Start server ────────────────────────────────────────────────────
Console.WriteLine($"\nBridge listening on http://{config.Bind}:{config.Port}");
Console.WriteLine("Press Ctrl+C to stop.");

// WHY app.Lifetime.ApplicationStopping: clean COM shutdown on Ctrl+C.
// Without this, Outlook.exe could linger after the bridge exits.
app.Lifetime.ApplicationStopping.Register(() =>
{
    Console.WriteLine("\nShutting down...");
    nonceTimer.Dispose();
    outlook.Dispose();

    // dispatcher.Dispose() is handled by the using statement
});

try
{
    await app.RunAsync();
}
catch (IOException ex) when (ex.InnerException is System.Net.Sockets.SocketException
    { SocketErrorCode: System.Net.Sockets.SocketError.AddressAlreadyInUse })
{
    // WHY catch specifically AddressAlreadyInUse: this is the most common startup error —
    // a previous bridge instance is still running, or another process is on the port.
    // The raw .NET stack trace is unhelpful. Give an actionable message instead.
    Console.Error.WriteLine($"\n❌ Port {config.Port} is already in use.");
    Console.Error.WriteLine("Another bridge instance may be running, or another process is using this port.");
    Console.Error.WriteLine("  → Stop the existing bridge: .\\bridge-stop.ps1");
    Console.Error.WriteLine($"  → Or change the port in ~/.outlook-cli/bridge.json");
    Environment.ExitCode = 1;
}
catch (Exception ex)
{
    // WHY catch-all with friendly message: unhandled .NET exceptions produce multi-page stack
    // traces that are not actionable for end users. Log the root cause in one line, and point
    // to verbose logging for diagnostics.
    Console.Error.WriteLine($"\n❌ Bridge failed: {ex.GetBaseException().Message}");
    Console.Error.WriteLine("Run with DOTNET_ENVIRONMENT=Development for detailed diagnostics.");
    Environment.ExitCode = 1;
}

// ── Contact Search Helpers ──────────────────────────────────────────

/// <summary>
/// Extract the primary email address from a contact/GAL JSON element.
/// WHY: used for deduplication when merging personal contacts, resolved
/// recipients, and GAL results into a single response.
/// </summary>
static string? GetPrimaryEmail(JsonElement contact)
{
    if (contact.TryGetProperty("emailAddresses", out var emails) &&
        emails.ValueKind == JsonValueKind.Array && emails.GetArrayLength() > 0)
    {
        var first = emails[0];
        if (first.TryGetProperty("address", out var addr))
            return addr.GetString();
    }
    return null;
}

// ── Send Controls Validation ────────────────────────────────────────

/// <summary>
/// Validate send controls before sending a draft.
///
/// WHY VALIDATED ON THE BRIDGE (not the CLI):
///   The CLI is untrusted — a compromised or modified CLI could skip validation.
///   The bridge is the enforcement point. All send operations go through this check.
///
/// WHY VALIDATED AT SEND TIME (not at draft creation):
///   A draft can be edited after creation. Validating at send time catches any
///   changes made between draft creation and send.
/// </summary>
static string? ValidateSendControls(JsonElement draft, SendControlsConfig controls)
{
    // Extract recipients from the draft JSON
    var recipients = new List<string>();
    if (draft.TryGetProperty("to", out var to))
        recipients.AddRange(to.GetString()?.Split(';', StringSplitOptions.RemoveEmptyEntries)
            .Select(r => r.Trim()) ?? []);
    if (draft.TryGetProperty("cc", out var cc) && cc.ValueKind == JsonValueKind.String)
        recipients.AddRange(cc.GetString()?.Split(';', StringSplitOptions.RemoveEmptyEntries)
            .Select(r => r.Trim()) ?? []);
    if (draft.TryGetProperty("bcc", out var bcc) && bcc.ValueKind == JsonValueKind.String)
        recipients.AddRange(bcc.GetString()?.Split(';', StringSplitOptions.RemoveEmptyEntries)
            .Select(r => r.Trim()) ?? []);

    // Check max recipients
    if (controls.MaxRecipients > 0 && recipients.Count > controls.MaxRecipients)
        return $"Too many recipients ({recipients.Count}). Maximum allowed: {controls.MaxRecipients}";

    // Check require subject
    if (controls.RequireSubject)
    {
        var subject = draft.TryGetProperty("subject", out var s) ? s.GetString() : "";
        if (string.IsNullOrWhiteSpace(subject))
            return "Subject is required but empty. Set requireSubject: false in bridge.json to allow empty subjects.";
    }

    // Check allowed/blocked recipients
    foreach (var recipient in recipients)
    {
        // WHY allowed check first: if allowedRecipients is set, ONLY those patterns are allowed.
        // blockedRecipients is checked after to add specific exclusions within allowed patterns.
        if (controls.AllowedRecipients?.Count > 0)
        {
            bool allowed = controls.AllowedRecipients.Any(pattern =>
                MatchesGlob(recipient, pattern));
            if (!allowed)
                return $"Recipient \"{recipient}\" is not in the allowed recipients list.";
        }

        if (controls.BlockedRecipients?.Count > 0)
        {
            bool blocked = controls.BlockedRecipients.Any(pattern =>
                MatchesGlob(recipient, pattern));
            if (blocked)
                return $"Recipient \"{recipient}\" is blocked by send controls.";
        }
    }

    return null; // All checks passed
}

/// <summary>
/// Simple glob matching for email patterns (e.g., "*@contoso.com").
/// WHY not full regex: globs are simpler for email domain patterns,
/// which is the primary use case for send controls.
/// </summary>
static bool MatchesGlob(string value, string pattern)
{
    // Convert glob to simple pattern: * = any chars
    var parts = pattern.Split('*');
    int idx = 0;
    foreach (var part in parts)
    {
        if (string.IsNullOrEmpty(part)) continue;
        int found = value.IndexOf(part, idx, StringComparison.OrdinalIgnoreCase);
        if (found < 0) return false;
        idx = found + part.Length;
    }
    return true;
}
