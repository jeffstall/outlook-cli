using System.Text.Json;
using System.Text.Json.Nodes;

using Microsoft.M365Tool.Common;

namespace Microsoft.M365Tool.Cli.Output;

/// <summary>
/// Stores pagination cursor state so --page next/prev works across CLI invocations.
///
/// WHY THIS EXISTS:
///   Each CLI invocation is a separate process with no shared memory. For --page next to
///   know where "next" is, the current page position must be persisted to disk between
///   invocations. Without this, the user would need to manually calculate --skip values.
///
/// WHY PER-COMMAND STATE:
///   State is saved per-command key (e.g., "mail-inbox", "mail-search") so that paginating
///   through inbox doesn't reset the user's position in a search result, and vice versa.
///
/// WHY hasNextLink IS STORED:
///   Graph API returns @odata.nextLink when more results exist. We store this boolean so
///   --page next can warn "no more pages" without making an extra API call to check.
/// </summary>
public static class PageState
{
    private static readonly string PagePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
        ".outlook-cli", "page-state.json");

    /// <summary>
    /// Save pagination state after a paginated response.
    /// </summary>
    public static void Save(string command, int currentSkip, int top, int resultCount, bool hasNextLink)
    {
        var dir = Path.GetDirectoryName(PagePath)!;
        if (!Directory.Exists(dir))
            Directory.CreateDirectory(dir);

        JsonObject allState;
        try
        {
            if (File.Exists(PagePath))
            {
                // WHY AtomicFileHelper.ReadAllTextSafe instead of File.ReadAllText:
                //   page-state.json is read-modify-written on every paginated command.
                //   Back-to-back CLI calls (common in integration tests) can overlap:
                //   one process writes while another reads. ReadAllTextSafe opens with
                //   FileShare.ReadWrite|Delete so concurrent atomic writes aren't blocked.
                var existing = AtomicFileHelper.ReadAllTextSafe(PagePath);
                allState = JsonNode.Parse(existing)?.AsObject() ?? new JsonObject();
            }
            else
            {
                allState = new JsonObject();
            }
        }
        catch
        {
            // WHY swallow: Corrupted page-state.json just means pagination resets.
            // The user runs their command again and gets a fresh first page — no data loss.
            allState = new JsonObject();
        }

        var entry = new JsonObject
        {
            ["hasNextLink"] = hasNextLink,
            ["currentSkip"] = currentSkip,
            ["top"] = top,
            ["resultCount"] = resultCount,
            ["timestamp"] = DateTime.UtcNow.ToString("o"),
        };

        allState[command] = entry;

        var options = new JsonSerializerOptions { WriteIndented = true };

        // WHY AtomicFileHelper: page-state.json is read-modify-written by every paginated
        // command. Without atomic writes, concurrent CLI processes can clobber each other's
        // pagination state, causing --page next/prev to jump to wrong pages.
        AtomicFileHelper.WriteAllTextAtomic(PagePath, allState.ToJsonString(options));
    }

    /// <summary>
    /// Get saved page state for a command. Returns (currentSkip, top, hasNextLink) or null.
    /// </summary>
    public static (int CurrentSkip, int Top, bool HasNextLink)? Get(string command)
    {
        if (!File.Exists(PagePath)) return null;

        try
        {
            // WHY AtomicFileHelper.ReadAllTextSafe: Same rationale as Save() above —
            // concurrent CLI processes may be writing page-state.json while we read it.
            var json = AtomicFileHelper.ReadAllTextSafe(PagePath);
            using var doc = JsonDocument.Parse(json);

            if (!doc.RootElement.TryGetProperty(command, out var entry))
                return null;

            var currentSkip = entry.TryGetProperty("currentSkip", out var s) ? s.GetInt32() : 0;
            var top = entry.TryGetProperty("top", out var t) ? t.GetInt32() : 25;
            var hasNext = entry.TryGetProperty("hasNextLink", out var n) && n.GetBoolean();

            return (currentSkip, top, hasNext);
        }
        catch
        {
            return null;
        }
    }
}
