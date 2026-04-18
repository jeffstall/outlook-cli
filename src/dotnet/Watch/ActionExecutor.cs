using System.Diagnostics;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Microsoft.M365Tool.Cli.Watch;

/// <summary>
/// Executes watch rule actions sequentially.
///
/// WHY SEQUENTIAL (not parallel):
///   Actions within a rule may depend on each other's effects. For example, "move" then
///   "mark-read" — if we move first, the message is in the right folder; if we ran them
///   in parallel, "mark-read" might fail because the message ID changed during the move.
///
/// WHY FAIL-FAST PER RULE:
///   If one action fails (e.g., "move" to a non-existent folder), remaining actions in
///   that rule are skipped. This prevents cascading errors — e.g., don't flag a message
///   that failed to move, because the user's intent was a sequence, not independent actions.
///   Other rules for the same event still execute independently.
///
/// WHY 30-SECOND DEFAULT TIMEOUT FOR "run" ACTIONS:
///   External commands (shell scripts, webhooks) could hang indefinitely. 30 seconds is long
///   enough for most notification scripts but short enough to not block the watch poll loop.
///   Users can override per-action in the watch config JSON.
///
/// WHY SHELL ESCAPING:
///   Template variables ({{subject}}, {{from}}) come from untrusted email data. Without
///   escaping, a subject line like "; rm -rf /" would execute arbitrary commands. The
///   single-quote wrapping prevents shell interpretation of special characters.
/// </summary>
public class ActionExecutor
{
    private readonly Microsoft.M365Tool.Cli.Graph.GraphClient _client;

    public ActionExecutor(Microsoft.M365Tool.Cli.Graph.GraphClient client)
    {
        _client = client;
    }

    /// <summary>Execute a list of actions for a matched rule.</summary>
    public async Task ExecuteAsync(List<WatchAction> actions, JsonElement eventData,
        string resourceType, CancellationToken ct = default)
    {
        foreach (var action in actions)
        {
            ct.ThrowIfCancellationRequested();
            try
            {
                await ExecuteActionAsync(action, eventData, resourceType, ct);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"  ⚠ Action '{action.Type}' failed: {ex.Message}");
                break; // Fail-fast: skip remaining actions in this rule
            }
        }
    }

    private async Task ExecuteActionAsync(WatchAction action, JsonElement eventData,
        string resourceType, CancellationToken ct)
    {
        switch (action.Type.ToLowerInvariant())
        {
            case "move":
                await ExecuteMoveAsync(action, eventData, ct);
                break;
            case "mark-read":
                await ExecuteMarkReadAsync(eventData, ct);
                break;
            case "flag":
                await ExecuteFlagAsync(eventData, true, ct);
                break;
            case "unflag":
                await ExecuteFlagAsync(eventData, false, ct);
                break;
            case "run":
                await ExecuteRunAsync(action, eventData, resourceType, ct);
                break;
            default:
                Console.Error.WriteLine($"  ⚠ Unknown action type: '{action.Type}'");
                break;
        }
    }

    private async Task ExecuteMoveAsync(WatchAction action, JsonElement eventData, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(action.Folder))
            throw new InvalidOperationException("'move' action requires a 'folder' parameter.");

        var messageId = GetStringProperty(eventData, "id");
        if (messageId == null) return;

        // Resolve folder name to ID
        var folderResult = await _client.GetAsync($"{_client.UserPath}/mailFolders?$filter=displayName eq '{action.Folder}'");
        if (!folderResult.HasValue) throw new InvalidOperationException($"Could not query folders.");
        var folders = folderResult.Value.GetProperty("value");
        if (folders.GetArrayLength() == 0)
            throw new InvalidOperationException($"Folder '{action.Folder}' not found.");

        var folderId = folders[0].GetProperty("id").GetString();
        var body = $"{{\"destinationId\":\"{folderId}\"}}";
        await _client.PostAsync($"{_client.UserPath}/messages/{messageId}/move", body);
    }

    private async Task ExecuteMarkReadAsync(JsonElement eventData, CancellationToken ct)
    {
        var messageId = GetStringProperty(eventData, "id");
        if (messageId == null) return;

        await _client.PatchAsync($"{_client.UserPath}/messages/{messageId}", "{\"isRead\":true}");
    }

    private async Task ExecuteFlagAsync(JsonElement eventData, bool flagged, CancellationToken ct)
    {
        var messageId = GetStringProperty(eventData, "id");
        if (messageId == null) return;

        var flagStatus = flagged ? "flagged" : "notFlagged";
        await _client.PatchAsync($"{_client.UserPath}/messages/{messageId}",
            $"{{\"flag\":{{\"flagStatus\":\"{flagStatus}\"}}}}");
    }

    private async Task ExecuteRunAsync(WatchAction action, JsonElement eventData,
        string resourceType, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(action.Command))
            throw new InvalidOperationException("'run' action requires a 'command' parameter.");

        var command = SubstituteTemplateVars(action.Command, eventData, resourceType);

        var isWindows = OperatingSystem.IsWindows();
        var psi = new ProcessStartInfo
        {
            FileName = isWindows ? "cmd.exe" : "/bin/sh",
            Arguments = isWindows ? $"/c {command}" : $"-c {command}",
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };

        using var process = Process.Start(psi)
            ?? throw new InvalidOperationException("Failed to start process.");

        using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
        cts.CancelAfter(action.Timeout);

        try
        {
            await process.WaitForExitAsync(cts.Token);
        }
        catch (OperationCanceledException)
        {
            try { process.Kill(entireProcessTree: true); } catch { }
            throw new TimeoutException($"Command timed out after {action.Timeout}ms.");
        }

        if (process.ExitCode != 0)
        {
            var stderr = await process.StandardError.ReadToEndAsync(ct);
            throw new InvalidOperationException($"Command exited with code {process.ExitCode}: {stderr.Trim()}");
        }
    }

    /// <summary>Replace {{variable}} placeholders with event data values.</summary>
    public static string SubstituteTemplateVars(string template, JsonElement eventData, string resourceType)
    {
        return Regex.Replace(template, @"\{\{(\w+)\}\}", match =>
        {
            var varName = match.Groups[1].Value;
            var value = GetTemplateValue(eventData, resourceType, varName);
            return ShellEscape(value);
        });
    }

    private static string GetTemplateValue(JsonElement data, string resourceType, string varName)
    {
        switch (varName.ToLowerInvariant())
        {
            case "message_id":
            case "event_id":
                return GetStringProperty(data, "id") ?? "";
            case "subject":
                return GetStringProperty(data, "subject") ?? "";
            case "from":
                if (data.TryGetProperty("from", out var from) &&
                    from.TryGetProperty("emailAddress", out var ea) &&
                    ea.TryGetProperty("address", out var addr))
                    return addr.GetString() ?? "";
                return "";
            case "to":
                if (data.TryGetProperty("toRecipients", out var to) &&
                    to.GetArrayLength() > 0 &&
                    to[0].TryGetProperty("emailAddress", out var toEa) &&
                    toEa.TryGetProperty("address", out var toAddr))
                    return toAddr.GetString() ?? "";
                return "";
            case "body_preview":
                return GetStringProperty(data, "bodyPreview") ?? "";
            case "importance":
                return GetStringProperty(data, "importance") ?? "";
            case "received_date":
                return GetStringProperty(data, "receivedDateTime") ?? "";
            case "organizer":
                if (data.TryGetProperty("organizer", out var org) &&
                    org.TryGetProperty("emailAddress", out var orgEa) &&
                    orgEa.TryGetProperty("address", out var orgAddr))
                    return orgAddr.GetString() ?? "";
                return "";
            case "start":
                return GetDateTimeProperty(data, "start") ?? "";
            case "end":
                return GetDateTimeProperty(data, "end") ?? "";
            case "location":
                if (data.TryGetProperty("location", out var loc) &&
                    loc.TryGetProperty("displayName", out var locName))
                    return locName.GetString() ?? "";
                return "";
            default:
                return "";
        }
    }

    private static string? GetStringProperty(JsonElement data, string name)
    {
        if (data.TryGetProperty(name, out var prop) && prop.ValueKind == JsonValueKind.String)
            return prop.GetString();
        return null;
    }

    private static string? GetDateTimeProperty(JsonElement data, string name)
    {
        if (data.TryGetProperty(name, out var prop))
        {
            if (prop.ValueKind == JsonValueKind.Object && prop.TryGetProperty("dateTime", out var dt))
                return dt.GetString();
            if (prop.ValueKind == JsonValueKind.String)
                return prop.GetString();
        }
        return null;
    }

    /// <summary>Escape a value for safe use in shell commands.</summary>
    private static string ShellEscape(string value)
    {
        if (string.IsNullOrEmpty(value)) return "''";
        return "'" + value.Replace("'", "'\\''") + "'";
    }
}
