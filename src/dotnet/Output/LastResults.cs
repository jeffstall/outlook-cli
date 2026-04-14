using System.Text.Json;
using System.Text.RegularExpressions;

namespace OutlookCli.Output;

/// <summary>
/// Maps short numeric IDs (#1, #2, ...) to full Graph API message IDs.
/// After inbox/search, the mapping is saved to ~/.outlook-cli/last-results.json.
/// Commands like read, reply, forward accept #N as shorthand.
/// </summary>
public static class LastResults
{
    private static readonly string ResultsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
        ".outlook-cli", "last-results.json");

    /// <summary>
    /// Save a mapping of 1-based indices to Graph message IDs.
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

        var dir = Path.GetDirectoryName(ResultsPath)!;
        if (!Directory.Exists(dir))
            Directory.CreateDirectory(dir);

        var json = JsonSerializer.Serialize(map, OutlookCliJsonContext.Default.DictionaryStringString);
        File.WriteAllText(ResultsPath, json);
    }

    /// <summary>
    /// Resolve a short ID (#1, 1) to a full Graph message ID.
    /// If the input is already a full ID (not a short number), returns it unchanged.
    /// Returns null if the short ID is not found.
    /// </summary>
    public static string? ResolveId(string? idOrShort)
    {
        if (string.IsNullOrEmpty(idOrShort))
            return idOrShort;

        // Strip leading #
        var cleaned = idOrShort.StartsWith('#') ? idOrShort[1..] : idOrShort;

        // If it's a small number (1-999), look up in last-results
        if (int.TryParse(cleaned, out var num) && num >= 1 && num <= 999)
        {
            if (!File.Exists(ResultsPath))
                return idOrShort; // no saved results, pass through

            try
            {
                var json = File.ReadAllText(ResultsPath);
                var map = JsonSerializer.Deserialize(json, OutlookCliJsonContext.Default.DictionaryStringString);
                if (map != null && map.TryGetValue(num.ToString(), out var fullId))
                    return fullId;
            }
            catch
            {
                // Corrupt file — pass through
            }

            return idOrShort; // not found, pass through
        }

        return idOrShort; // already a full ID
    }
}
