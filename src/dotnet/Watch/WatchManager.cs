using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Watch;

/// <summary>
/// Multi-job watch orchestrator. Loads a watch config, creates shared GraphClients
/// per account, and runs independent WatchJob loops concurrently with graceful shutdown.
/// </summary>
public class WatchManager
{
    private readonly WatchConfigData _config;
    private readonly Func<string, Microsoft.M365Tool.Cli.Graph.GraphClient> _createClient;
    private readonly bool _jsonl;

    public WatchManager(WatchConfigData config, Func<string, Microsoft.M365Tool.Cli.Graph.GraphClient> createClient, bool jsonl = false)
    {
        _config = config;
        _createClient = createClient;
        _jsonl = jsonl;
    }

    /// <summary>Start all watch jobs and run until cancelled.</summary>
    public async Task RunAsync(CancellationToken ct)
    {
        Console.Error.WriteLine($"Starting {_config.Watches.Count} watch job(s)...");

        // Create shared GraphClients per unique account
        var clients = new Dictionary<string, Microsoft.M365Tool.Cli.Graph.GraphClient>(StringComparer.OrdinalIgnoreCase);
        foreach (var watch in _config.Watches)
        {
            if (!clients.ContainsKey(watch.Account))
                clients[watch.Account] = _createClient(watch.Account);
        }

        // Start all jobs concurrently
        var jobs = _config.Watches.Select(watch =>
        {
            var client = clients[watch.Account];
            var job = new WatchJob(watch, client, _jsonl);
            return job.RunAsync(ct);
        }).ToArray();

        try
        {
            await Task.WhenAll(jobs);
        }
        catch (OperationCanceledException)
        {
            Console.Error.WriteLine("\nWatch stopped.");
        }
    }
}

/// <summary>
/// A single watch job — polls one resource (mail folder or calendar) at a configured schedule,
/// evaluates rules against changes, and executes matched actions.
/// </summary>
public class WatchJob
{
    private readonly WatchEntry _watch;
    private readonly Microsoft.M365Tool.Cli.Graph.GraphClient _client;
    private readonly DeltaService _delta;
    private readonly ActionExecutor _actions;
    private readonly bool _jsonl;

    public WatchJob(WatchEntry watch, Microsoft.M365Tool.Cli.Graph.GraphClient client, bool jsonl)
    {
        _watch = watch;
        _client = client;
        _jsonl = jsonl;

        var store = new DeltaStore($"{watch.Account}-{watch.Id}");
        _delta = new DeltaService(client, store);
        _actions = new ActionExecutor(client);
    }

    public async Task RunAsync(CancellationToken ct)
    {
        var schedule = ScheduleParser.Parse(_watch.Schedule);
        Console.Error.WriteLine($"  [{_watch.Id}] Watching {_watch.Resource}/{_watch.Folder} " +
                                $"every {_watch.Schedule} for account '{_watch.Account}'");

        // Initial sync (suppress events to avoid spam on first run)
        try
        {
            if (_watch.Resource == "mail")
                await _delta.SyncMailAsync(_watch.Folder, ct);
            else
                await _delta.SyncCalendarAsync(ct);
            Console.Error.WriteLine($"  [{_watch.Id}] Initial sync complete.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"  [{_watch.Id}] ⚠ Initial sync failed: {ex.Message}");
        }

        // Poll loop
        while (!ct.IsCancellationRequested)
        {
            // Wait for next scheduled run (interruptible every 1s)
            var waitMs = schedule.IntervalMs;
            while (waitMs > 0 && !ct.IsCancellationRequested)
            {
                var delay = Math.Min(waitMs, 1000);
                await Task.Delay(delay, ct).ConfigureAwait(false);
                waitMs -= delay;
            }
            if (ct.IsCancellationRequested) break;

            try
            {
                DeltaResult result;
                if (_watch.Resource == "mail")
                    result = await _delta.SyncMailAsync(_watch.Folder, ct);
                else
                    result = await _delta.SyncCalendarAsync(ct);

                // Process changes
                foreach (var item in result.Changed)
                {
                    EmitEvent(_watch.Resource == "mail" ? "mail.changed" : "calendar.changed", item);

                    // Evaluate rules
                    if (_watch.Rules.Count > 0)
                    {
                        var matched = RulesEngine.EvaluateRules(item, _watch.Resource, _watch.Rules);
                        foreach (var rule in matched)
                        {
                            if (!_jsonl)
                                Console.Error.WriteLine($"  [{_watch.Id}] Rule '{rule.Id}' matched, executing {rule.Actions.Count} action(s)...");
                            await _actions.ExecuteAsync(rule.Actions, item, _watch.Resource, ct);
                        }
                    }
                }

                // Log removals
                foreach (var removedId in result.Removed)
                {
                    var removedDoc = JsonDocument.Parse($"{{\"id\":\"{removedId}\"}}");
                    EmitEvent(_watch.Resource == "mail" ? "mail.removed" : "calendar.removed",
                        removedDoc.RootElement.Clone());
                }
            }
            catch (OperationCanceledException) { break; }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"  [{_watch.Id}] ⚠ Sync error: {ex.Message}");
            }
        }
    }

    private void EmitEvent(string type, JsonElement data)
    {
        if (_jsonl)
        {
            var evt = new
            {
                type,
                timestamp = DateTime.UtcNow.ToString("o"),
                watchId = _watch.Id,
                data = data,
            };

            // Use Utf8JsonWriter for NativeAOT compatibility
            using var stream = new MemoryStream();
            using var writer = new Utf8JsonWriter(stream);
            writer.WriteStartObject();
            writer.WriteString("type", type);
            writer.WriteString("timestamp", DateTime.UtcNow.ToString("o"));
            writer.WriteString("watchId", _watch.Id);
            writer.WritePropertyName("data");
            data.WriteTo(writer);
            writer.WriteEndObject();
            writer.Flush();
            Console.Out.WriteLine(System.Text.Encoding.UTF8.GetString(stream.ToArray()));
        }
        else
        {
            var subject = data.TryGetProperty("subject", out var s) ? s.GetString() : "(no subject)";
            var from = "";
            if (data.TryGetProperty("from", out var f) &&
                f.TryGetProperty("emailAddress", out var ea) &&
                ea.TryGetProperty("address", out var addr))
                from = addr.GetString() ?? "";

            if (type.Contains("removed"))
            {
                var id = data.TryGetProperty("id", out var idProp) ? idProp.GetString() : "?";
                Console.Error.WriteLine($"  [{_watch.Id}] {type}: {id}");
            }
            else
            {
                Console.Error.WriteLine($"  [{_watch.Id}] {type}: {from} — {subject}");
            }
        }
    }
}
