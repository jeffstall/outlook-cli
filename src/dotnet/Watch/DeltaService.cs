using System.Text.Json;

using Microsoft.M365Tool.Common;

namespace Microsoft.M365Tool.Cli.Watch;

/// <summary>
/// Delta query engine for Microsoft Graph API.
/// Delta queries return only changes since the last sync, making frequent polling efficient.
/// Delta tokens are persisted to ~/.outlook-cli/delta-{alias}.json so the CLI
/// can resume across restarts.
/// </summary>
public class DeltaService
{
    private readonly Microsoft.M365Tool.Cli.Graph.GraphClient _client;
    private readonly DeltaStore _store;

    public DeltaService(Microsoft.M365Tool.Cli.Graph.GraphClient client, DeltaStore store)
    {
        _client = client;
        _store = store;
    }

    /// <summary>
    /// Execute a delta query for mail messages in a folder.
    /// Returns changed/removed items since last sync.
    /// </summary>
    public async Task<DeltaResult> SyncMailAsync(string folder = "Inbox", CancellationToken ct = default)
    {
        var resourceKey = $"mail:{folder}";
        var deltaLink = _store.GetDeltaLink(resourceKey);

        string url;
        if (deltaLink != null)
        {
            url = deltaLink;
        }
        else
        {
            var fields = "id,subject,from,receivedDateTime,bodyPreview,isRead,importance,flag,hasAttachments";
            url = $"{_client.UserPath}/mailFolders/{folder}/messages/delta?$select={fields}";
        }

        return await ExecuteDeltaAsync(url, resourceKey, ct);
    }

    /// <summary>
    /// Execute a delta query for calendar events (rolling 30-day window).
    /// </summary>
    public async Task<DeltaResult> SyncCalendarAsync(CancellationToken ct = default)
    {
        var resourceKey = "calendar:rolling30d";
        var deltaLink = _store.GetDeltaLink(resourceKey);

        string url;
        if (deltaLink != null)
        {
            url = deltaLink;
        }
        else
        {
            var start = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ");
            var end = DateTime.UtcNow.AddDays(30).ToString("yyyy-MM-ddTHH:mm:ssZ");
            url = $"{_client.UserPath}/calendarView/delta?startDateTime={start}&endDateTime={end}";
        }

        return await ExecuteDeltaAsync(url, resourceKey, ct);
    }

    private async Task<DeltaResult> ExecuteDeltaAsync(string url, string resourceKey, CancellationToken ct)
    {
        var changed = new List<JsonElement>();
        var removed = new List<string>();
        bool isInitialSync = _store.GetDeltaLink(resourceKey) == null;
        int pageCount = 0;

        try
        {
            while (url != null && pageCount < 50)
            {
                ct.ThrowIfCancellationRequested();
                pageCount++;

                var resultNullable = await _client.GetAsync(url);
                if (!resultNullable.HasValue) break;
                var result = resultNullable.Value;

                // Process items on this page
                if (result.TryGetProperty("value", out var values) && values.ValueKind == JsonValueKind.Array)
                {
                    foreach (var item in values.EnumerateArray())
                    {
                        if (item.TryGetProperty("@removed", out _))
                        {
                            var removedId = item.TryGetProperty("id", out var idProp) ? idProp.GetString() : null;
                            if (removedId != null)
                                removed.Add(removedId);
                        }
                        else
                        {
                            changed.Add(item.Clone());
                        }
                    }
                }

                // Follow pagination or save delta link
                if (result.TryGetProperty("@odata.nextLink", out var nextLink))
                {
                    url = nextLink.GetString()!;
                }
                else if (result.TryGetProperty("@odata.deltaLink", out var dLink))
                {
                    _store.SetDeltaLink(resourceKey, dLink.GetString()!);
                    url = null!;
                }
                else
                {
                    url = null!;
                }
            }
        }
        catch (HttpRequestException ex) when (IsDeltaTokenExpired(ex))
        {
            Console.Error.WriteLine($"  ⚠ Delta token expired for {resourceKey}, performing full re-sync...");
            _store.ClearDeltaLink(resourceKey);
            return await ExecuteDeltaAsync(
                resourceKey.StartsWith("mail:") 
                    ? BuildMailDeltaUrl(resourceKey.Substring(5))
                    : BuildCalendarDeltaUrl(),
                resourceKey, ct);
        }

        return new DeltaResult
        {
            Changed = changed,
            Removed = removed,
            IsInitialSync = isInitialSync,
            PageCount = pageCount,
        };
    }

    private string BuildMailDeltaUrl(string folder)
    {
        var fields = "id,subject,from,receivedDateTime,bodyPreview,isRead,importance,flag,hasAttachments";
        return $"{_client.UserPath}/mailFolders/{folder}/messages/delta?$select={fields}";
    }

    private string BuildCalendarDeltaUrl()
    {
        var start = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ");
        var end = DateTime.UtcNow.AddDays(30).ToString("yyyy-MM-ddTHH:mm:ssZ");
        return $"{_client.UserPath}/calendarView/delta?startDateTime={start}&endDateTime={end}";
    }

    private static bool IsDeltaTokenExpired(HttpRequestException ex)
    {
        // Graph returns 410 Gone or 404 for expired delta tokens
        var statusCode = (int?)ex.StatusCode;
        return statusCode == 410 || statusCode == 404;
    }
}

/// <summary>
/// Persisted delta state for an account.
/// Maps resource keys ("mail:Inbox", "calendar:rolling30d") to delta link URLs.
/// </summary>
public class DeltaStore
{
    private readonly string _filePath;
    private Dictionary<string, string> _tokens;

    public DeltaStore(string accountAlias)
    {
        var configDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".outlook-cli");
        Directory.CreateDirectory(configDir);
        _filePath = Path.Combine(configDir, $"delta-{accountAlias}.json");
        _tokens = Load();
    }

    public string? GetDeltaLink(string resourceKey)
    {
        return _tokens.TryGetValue(resourceKey, out var link) ? link : null;
    }

    public void SetDeltaLink(string resourceKey, string deltaLink)
    {
        _tokens[resourceKey] = deltaLink;
        Save();
    }

    public void ClearDeltaLink(string resourceKey)
    {
        _tokens.Remove(resourceKey);
        Save();
    }

    private Dictionary<string, string> Load()
    {
        if (!File.Exists(_filePath))
            return new Dictionary<string, string>();

        try
        {
            // WHY AtomicFileHelper.ReadAllTextSafe instead of File.ReadAllText:
            //   Delta token files (delta-{alias}.json) are written after every watch poll cycle.
            //   In multi-job watch mode, multiple watchers may run concurrently, each updating
            //   their own delta tokens. ReadAllTextSafe uses FileShare.ReadWrite|Delete to
            //   avoid blocking concurrent atomic writers. See AtomicFileHelper.cs.
            var json = AtomicFileHelper.ReadAllTextSafe(_filePath);
            return JsonSerializer.Deserialize(json, OutlookCliJsonContext.Default.DictionaryStringString)
                ?? new Dictionary<string, string>();
        }
        catch
        {
            // WHY swallow: Corrupted delta file just means we do a full re-sync on next poll.
            // This is safe — delta queries are idempotent, and a full sync just returns more data.
            return new Dictionary<string, string>();
        }
    }

    private void Save()
    {
        var json = JsonSerializer.Serialize(_tokens, OutlookCliJsonContext.Default.DictionaryStringString);

        // WHY AtomicFileHelper: Delta tokens are the #2 most frequently written shared file
        // (after last-results.json). Watch mode polls every 30-60s and writes the new delta
        // link after each cycle. Without atomic writes, a crash mid-write loses the delta
        // token, forcing an expensive full re-sync on next startup.
        AtomicFileHelper.WriteAllTextAtomic(_filePath, json);
    }
}

/// <summary>Result of a delta query — changed items, removed IDs, sync status.</summary>
public class DeltaResult
{
    public List<JsonElement> Changed { get; set; } = new();
    public List<string> Removed { get; set; } = new();
    public bool IsInitialSync { get; set; }
    public int PageCount { get; set; }
}
