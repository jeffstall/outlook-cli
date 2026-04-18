using System.Text.Json;
using System.Text.RegularExpressions;

using Microsoft.M365Tool.Common;

namespace Microsoft.M365Tool.Cli.Output;

/// <summary>
/// Maps short numeric IDs (#1, #2, ...) to full Graph API message IDs.
/// After inbox/search, the mapping is saved to ~/.outlook-cli/last-results.json.
/// Commands like read, reply, forward accept #N as shorthand.
///
/// FILE CONTENTION FIX (2026-04):
///   Previously used File.WriteAllText/ReadAllText directly, which caused
///   "file is being used by another process" errors during .NET integration tests.
///   Root cause: integration tests spawn CLI processes back-to-back, and on Windows,
///   File.WriteAllText holds an exclusive lock. The next CLI process tries to read
///   the file before the previous process's handle is fully released.
///
///   Fixed by switching to AtomicFileHelper which uses temp-file-then-replace writes
///   and FileShare.ReadWrite|Delete reads. See AtomicFileHelper.cs for full rationale.
/// </summary>
public static class LastResults
{
    private static readonly string ResultsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
        ".outlook-cli", "last-results.json");

    /// <summary>
    /// Save a mapping of 1-based indices to Graph message IDs.
    ///
    /// Uses atomic write (temp file + replace) to prevent concurrent read failures.
    /// WHY: Every `mail inbox` and `mail search` call overwrites this file. During
    /// test runs, the next command may try to read it before this write completes.
    /// Atomic writes ensure readers see either the old mapping or the new one — never
    /// a partial/empty file that would cause "short ID not found" errors.
    /// </summary>
    public static void SaveResultIds(JsonElement messages)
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

        var json = JsonSerializer.Serialize(map, OutlookCliJsonContext.Default.DictionaryStringString);

        // AtomicFileHelper.WriteAllTextAtomic handles directory creation, temp file,
        // and atomic replace. See AtomicFileHelper.cs for why this is needed on Windows.
        AtomicFileHelper.WriteAllTextAtomic(ResultsPath, json);
    }

    /// <summary>
    /// Resolve a short ID (#1, 1) to a full Graph message ID.
    /// If the input is already a full ID (not a short number), returns it unchanged.
    /// Returns null if the short ID is not found.
    ///
    /// Uses safe reads with retry to handle transient file locking from concurrent writers.
    /// WHY: During test runs, another CLI process may be atomically replacing this file
    /// at the exact moment we try to read it. AtomicFileHelper.ReadAllTextSafe opens the
    /// file with FileShare.Delete so it doesn't block the writer's replace operation,
    /// and retries on IOException for transient lock contention.
    /// </summary>
    public static string? ResolveId(string? idOrShort)
    {
        if (string.IsNullOrEmpty(idOrShort))
            return idOrShort;

        // Strip leading # — users can write "1" or "#1" interchangeably
        var cleaned = idOrShort.StartsWith('#') ? idOrShort[1..] : idOrShort;

        // If it's a small number (1-999), look up in last-results.
        // Full Graph IDs are always long alphanumeric strings, so this numeric check
        // reliably distinguishes short IDs from full IDs without ambiguity.
        if (int.TryParse(cleaned, out var num) && num >= 1 && num <= 999)
        {
            if (!File.Exists(ResultsPath))
                return idOrShort; // no saved results, pass through

            try
            {
                // ReadAllTextSafe: retries on IOException, opens with FileShare.Delete
                // to avoid blocking concurrent atomic writes. See AtomicFileHelper.cs.
                var json = AtomicFileHelper.ReadAllTextSafe(ResultsPath);
                var map = JsonSerializer.Deserialize(json, OutlookCliJsonContext.Default.DictionaryStringString);
                if (map != null && map.TryGetValue(num.ToString(), out var fullId))
                    return fullId;
            }
            catch
            {
                // Corrupt or unreadable file — pass through the raw ID.
                // This is non-fatal: the Graph API will return a clear "not found" error
                // if the raw numeric string isn't a valid message ID.
            }

            return idOrShort; // not found, pass through
        }

        return idOrShort; // already a full ID
    }
}
