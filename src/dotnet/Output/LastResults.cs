using System.Text.Json;
using System.Text.RegularExpressions;

using Microsoft.M365Tool.Common;

namespace Microsoft.M365Tool.Cli.Output;

/// <summary>
/// Maps short numeric IDs (1, 2, ...) to full Graph API IDs, with account tracking.
/// After inbox/search/calendar list, the mapping is saved to ~/.outlook-cli/last-results.json
/// along with the account alias that produced the results. Commands like read, reply, view
/// accept short IDs as shorthand and automatically use the stored account.
///
/// Plain numeric IDs (without #) are recommended because # is the comment character in
/// PowerShell and causes silent failures. Both "1" and "#1" are accepted for bash compat.
///
/// FILE CONTENTION FIX (2026-04):
///   Uses AtomicFileHelper for temp-file-then-replace writes and FileShare.ReadWrite|Delete
///   reads. See AtomicFileHelper.cs for full rationale on why this prevents "file is being
///   used by another process" errors during concurrent test runs.
/// </summary>
public static class LastResults
{
    private static readonly string ResultsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
        ".outlook-cli", "last-results.json");

    /// <summary>
    /// Save a mapping of 1-based indices to Graph IDs, along with the account alias
    /// and result type (mail/calendar). The stored account lets follow-up commands
    /// (read, view, delete, send) automatically use the correct account without the
    /// user re-specifying --account.
    ///
    /// Uses atomic write (temp file + replace) to prevent concurrent read failures.
    /// </summary>
    /// <param name="messages">JSON array of Graph API objects with "id" property</param>
    /// <param name="accountAlias">Account alias that produced these results (e.g., "work")</param>
    /// <param name="type">Result type: "mail" or "calendar" (informational)</param>
    public static void SaveResultIds(JsonElement messages, string? accountAlias = null, string? type = null)
    {
        if (messages.ValueKind != JsonValueKind.Array)
            return;

        var map = new Dictionary<string, string>();
        var index = 1;
        foreach (var msg in messages.EnumerateArray())
        {
            if (msg.TryGetProperty("id", out var idProp))
            {
                map[index.ToString()] = idProp.GetString() ?? "";
            }
            index++;
        }

        // Build the full result data including account context. The format matches the
        // Node.js implementation so both runtimes can read each other's last-results.json.
        var data = new LastResultsData
        {
            Timestamp = DateTime.UtcNow.ToString("O"),
            Count = map.Count,
            Ids = map,
            AccountAlias = accountAlias,
            Type = type,
        };
        var json = JsonSerializer.Serialize(data, OutlookCliJsonContext.Default.LastResultsData);
        AtomicFileHelper.WriteAllTextAtomic(ResultsPath, json);
    }

    /// <summary>
    /// Resolve a short ID (1, #1) to a full Graph ID, returning both the resolved ID
    /// and the account alias that produced the original results. If the input is already
    /// a full ID (not a short number), returns it unchanged with no account context.
    ///
    /// Commands should use the returned accountAlias when no explicit --account flag was
    /// provided, falling back to the default account when accountAlias is null.
    /// </summary>
    /// <returns>Tuple of (resolvedId, accountAlias). accountAlias is null for full IDs
    /// or when last-results doesn't have account information (backward compat).</returns>
    public static (string? Id, string? AccountAlias) ResolveId(string? idOrShort)
    {
        if (string.IsNullOrEmpty(idOrShort))
            return (idOrShort, null);

        // Strip leading # — users can write "1" or "#1" interchangeably. Plain numbers
        // are preferred because # is the comment character in PowerShell.
        var cleaned = idOrShort.StartsWith('#') ? idOrShort[1..] : idOrShort;

        // If it's a small number (1-999), look up in last-results. Full Graph IDs are
        // always long alphanumeric strings, so this check reliably distinguishes them.
        if (int.TryParse(cleaned, out var num) && num >= 1 && num <= 999)
        {
            if (!File.Exists(ResultsPath))
                return (idOrShort, null);

            try
            {
                var json = AtomicFileHelper.ReadAllTextSafe(ResultsPath);
                var data = JsonSerializer.Deserialize(json, OutlookCliJsonContext.Default.LastResultsData);
                if (data?.Ids != null && data.Ids.TryGetValue(num.ToString(), out var fullId))
                    return (fullId, data.AccountAlias);

                // Backward compat: try reading as plain Dictionary<string, string> (old format
                // before accountAlias was added). This handles files written by older versions.
                var map = JsonSerializer.Deserialize(json, OutlookCliJsonContext.Default.DictionaryStringString);
                if (map != null && map.TryGetValue(num.ToString(), out var legacyId))
                    return (legacyId, null);
            }
            catch
            {
                // Corrupt or unreadable file — pass through the raw ID. The Graph API will
                // return a clear "not found" error if the raw numeric string isn't valid.
            }

            return (idOrShort, null);
        }

        return (idOrShort, null);  // Already a full ID — no account inference
    }
}

/// <summary>
/// Data model for ~/.outlook-cli/last-results.json. Matches the Node.js format so both
/// runtimes can read each other's files. The accountAlias and type fields are optional
/// for backward compatibility with files written before this enhancement.
/// </summary>
internal class LastResultsData
{
    public string? Timestamp { get; set; }
    public int Count { get; set; }
    public Dictionary<string, string>? Ids { get; set; }
    public string? AccountAlias { get; set; }
    public string? Type { get; set; }
}
