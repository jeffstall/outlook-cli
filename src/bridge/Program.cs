using System.Text.Json;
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
///   1. Load config from ~/.outlook-cli/bridge.json
///   2. Start STA dispatcher (dedicated COM thread with message pump)
///   3. Connect to Outlook via COM
///   4. Start HTTP server (Kestrel/minimal API)
///   5. Run until Ctrl+C or SIGTERM
///
/// DEPLOYMENT MODEL:
///   This is a PER-USER DESKTOP AGENT, not a system service.
///   WHY: Outlook COM automation is not supported in Session 0 (Windows service context).
///   Outlook needs an interactive user session with a logged-in profile. The bridge must
///   run in the same user session as Outlook Desktop.
///   Start it manually, via Task Scheduler (at logon), or as a startup shortcut.
/// </summary>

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

// WHY suppress ASP.NET Core startup logs:
// The bridge is a focused tool, not a general web app. Default ASP.NET logs are noisy.
builder.Logging.SetMinimumLevel(LogLevel.Warning);

var app = builder.Build();

// ── Security middleware ─────────────────────────────────────────────
// WHY middleware (not per-route auth): centralizes auth + mode enforcement.
// Every request goes through this, preventing accidental bypasses.
app.Use(async (context, next) =>
{
    var method = context.Request.Method;
    var path = context.Request.Path.Value ?? "/";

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
app.MapGet("/health", () =>
{
    if (outlook.IsConnected)
        return Results.Ok(new { status = "healthy", outlook = "connected", mode = config.Mode });
    else
        return Results.StatusCode(503);
});

// ── Mail endpoints ──────────────────────────────────────────────────

/// <summary>List messages in a folder.</summary>
app.MapGet("/api/mail/list", async (string? folder, int? top, int? skip) =>
{
    try
    {
        var messages = await outlook.ListMessagesAsync(
            folder ?? "Inbox", top ?? 25, skip ?? 0);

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
app.MapGet("/api/mail/{id}", async (string id) =>
{
    try
    {
        var message = await outlook.GetMessageAsync(id);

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

await app.RunAsync();
