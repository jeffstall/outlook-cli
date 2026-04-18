using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Watch;

/// <summary>
/// Loads and validates watch configuration JSON files.
///
/// WHY SEPARATE CONFIG FILE (not CLI flags):
///   Multi-job watch mode requires defining multiple watchers with different accounts,
///   resources, schedules, and automation rules. This is too complex for CLI flags.
///   The JSON config file (--config watches.json) lets users define complex automations
///   that persist across sessions and can be version-controlled.
///
/// WHY UNIQUE IDs ARE REQUIRED:
///   Each watch entry has a unique ID for two reasons:
///   1. Delta tokens are keyed by watch ID — duplicate IDs would share delta state,
///      causing missed events or duplicate processing.
///   2. Log messages reference watch IDs for debugging — duplicates make logs ambiguous.
///
/// WHY RESOURCE LIMITED TO "mail" AND "calendar":
///   Graph delta queries only support these two resource types. Contacts, tasks, and
///   OneDrive have different change-tracking mechanisms. Validating here gives a clear
///   error message instead of a cryptic Graph API 400 at runtime.
/// </summary>
public static class WatchConfig
{
    /// <summary>Load and validate a watch config file.</summary>
    public static WatchConfigData Load(string configPath)
    {
        if (!File.Exists(configPath))
            throw new FileNotFoundException($"Watch config not found: {configPath}");

        var json = File.ReadAllText(configPath);
        var config = JsonSerializer.Deserialize<WatchConfigData>(json, OutlookCliJsonContext.Default.WatchConfigData)
            ?? throw new InvalidOperationException("Watch config parsed as null");

        Validate(config);
        return config;
    }

    /// <summary>Validate a watch config — required fields, unique IDs, valid schedules.</summary>
    public static void Validate(WatchConfigData config)
    {
        if (config.Watches == null || config.Watches.Count == 0)
            throw new InvalidOperationException("Watch config must contain at least one 'watches' entry.");

        var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var watch in config.Watches)
        {
            if (string.IsNullOrWhiteSpace(watch.Id))
                throw new InvalidOperationException("Each watch entry must have an 'id'.");
            if (!ids.Add(watch.Id))
                throw new InvalidOperationException($"Duplicate watch ID: '{watch.Id}'.");
            if (string.IsNullOrWhiteSpace(watch.Account))
                throw new InvalidOperationException($"Watch '{watch.Id}' must specify an 'account'.");
            if (watch.Resource != "mail" && watch.Resource != "calendar")
                throw new InvalidOperationException($"Watch '{watch.Id}' resource must be 'mail' or 'calendar'.");
            if (string.IsNullOrWhiteSpace(watch.Schedule))
                throw new InvalidOperationException($"Watch '{watch.Id}' must specify a 'schedule'.");

            // Validate schedule parses
            ScheduleParser.Parse(watch.Schedule);
        }
    }
}

// ── Data models ─────────────────────────────────────────────────────────────

public class WatchConfigData
{
    public List<WatchEntry> Watches { get; set; } = new();
}

public class WatchEntry
{
    public string Id { get; set; } = "";
    public string Account { get; set; } = "";
    public string Resource { get; set; } = "mail";
    public string Folder { get; set; } = "Inbox";
    public string Schedule { get; set; } = "60s";
    public List<WatchRule> Rules { get; set; } = new();
}

public class WatchRule
{
    public string Id { get; set; } = "";
    public Dictionary<string, JsonElement> Conditions { get; set; } = new();
    public List<WatchAction> Actions { get; set; } = new();
}

public class WatchAction
{
    public string Type { get; set; } = "";
    public string? Folder { get; set; }
    public string? Command { get; set; }
    public int Timeout { get; set; } = 30000;
}
