using System.Text.Json;
using System.Text.Json.Nodes;

namespace OutlookCli.Output;

/// <summary>
/// Stores pagination cursor state so --page next/prev works across CLI invocations.
/// State is saved per-command (e.g., "mail-inbox", "mail-search") in ~/.outlook-cli/page-state.json.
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
                var existing = File.ReadAllText(PagePath);
                allState = JsonNode.Parse(existing)?.AsObject() ?? new JsonObject();
            }
            else
            {
                allState = new JsonObject();
            }
        }
        catch
        {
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
        File.WriteAllText(PagePath, allState.ToJsonString(options));
    }

    /// <summary>
    /// Get saved page state for a command. Returns (currentSkip, top, hasNextLink) or null.
    /// </summary>
    public static (int CurrentSkip, int Top, bool HasNextLink)? Get(string command)
    {
        if (!File.Exists(PagePath)) return null;

        try
        {
            var json = File.ReadAllText(PagePath);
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
