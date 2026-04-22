using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// ICalendarProvider implementation that routes operations through the COM Bridge.
///
/// WHY THIS CLASS: same rationale as BridgeMailProvider — when an enterprise blocks
/// Graph API, calendar operations go through the COM Bridge server instead.
/// See BridgeMailProvider.cs for the full design rationale.
///
/// WHY DUPLICATED HTTP HELPERS (not shared with BridgeMailProvider):
///   The HTTP helpers are ~30 lines each. Extracting them to a shared base class would
///   add inheritance complexity for minimal code savings. If a third provider type emerges,
///   we should extract a BridgeHttpClient base class at that point.
/// </summary>
public class BridgeCalendarProvider : ICalendarProvider
{
    private readonly HttpClient _client;
    private readonly string _baseUrl;
    private readonly string _secret;
    private readonly string? _bridgeAccount;

    public BridgeCalendarProvider(string bridgeUrl, string bridgeSecret, string? bridgeAccount = null)
    {
        _baseUrl = bridgeUrl.TrimEnd('/');
        _secret = bridgeSecret;
        _bridgeAccount = bridgeAccount;
        _client = new HttpClient();
    }

    public async Task<JsonElement?> GetTodayEventsAsync(string? timezone = null)
    {
        var start = DateTime.Today.ToString("o");
        var end = DateTime.Today.AddDays(1).ToString("o");
        return ExtractValue(await GetAsync($"/api/calendar/events?start={start}&end={end}"));
    }

    public async Task<JsonElement?> GetWeekEventsAsync(string? timezone = null)
    {
        var start = DateTime.Today.ToString("o");
        var end = DateTime.Today.AddDays(7).ToString("o");
        return ExtractValue(await GetAsync($"/api/calendar/events?start={start}&end={end}"));
    }

    public async Task<JsonElement?> GetEventsInRangeAsync(
        string start, string end, string? timezone = null, int top = 50)
    {
        var url = $"/api/calendar/events?start={Uri.EscapeDataString(start)}&end={Uri.EscapeDataString(end)}&top={top}";
        return ExtractValue(await GetAsync(url));
    }

    /// <summary>
    /// Extract "value" array from bridge response wrapper.
    /// WHY: same as BridgeMailProvider — bridge returns { "value": [...] } but
    /// the output formatter expects a raw JSON array.
    /// </summary>
    private static JsonElement? ExtractValue(JsonElement response)
    {
        if (response.ValueKind == JsonValueKind.Object && response.TryGetProperty("value", out var val))
            return val;
        return response;
    }

    public async Task<JsonElement?> GetEventAsync(string eventId)
    {
        return await GetAsync($"/api/calendar/{Uri.EscapeDataString(eventId)}");
    }

    public async Task<JsonElement?> ListCalendarsAsync()
    {
        // WHY not implemented: Outlook COM doesn't have a simple "list calendars" API
        // equivalent to Graph's /calendars. The default calendar folder is always used.
        // Return a single-item result representing the default calendar.
        var calObj = new JsonObject
        {
            ["id"] = "default",
            ["name"] = "Calendar",
            ["isDefaultCalendar"] = true
        };
        var defaultCal = new JsonArray();

        // WHY explicit cast to JsonNode: JsonArray.Add<T> uses reflection for non-primitive
        // types, which breaks NativeAOT. Adding as JsonNode avoids the generic overload.
        defaultCal.Add((JsonNode)calObj);
        return JsonDocument.Parse(defaultCal.ToJsonString()).RootElement.Clone();
    }

    public async Task<JsonElement?> CreateEventAsync(string eventDataJson)
    {
        var input = JsonDocument.Parse(eventDataJson).RootElement;
        var payload = new JsonObject();

        if (input.TryGetProperty("subject", out var subj))
            payload["subject"] = subj.GetString();

        // WHY extract dateTime from Graph API shape: Graph uses { start: { dateTime, timeZone } }
        // The bridge expects flat start/end strings.
        if (input.TryGetProperty("start", out var startObj))
        {
            if (startObj.ValueKind == JsonValueKind.Object && startObj.TryGetProperty("dateTime", out var dt))
                payload["start"] = dt.GetString();
            else
                payload["start"] = startObj.GetString();
        }

        if (input.TryGetProperty("end", out var endObj))
        {
            if (endObj.ValueKind == JsonValueKind.Object && endObj.TryGetProperty("dateTime", out var dt))
                payload["end"] = dt.GetString();
            else
                payload["end"] = endObj.GetString();
        }

        if (input.TryGetProperty("location", out var loc))
        {
            if (loc.ValueKind == JsonValueKind.Object && loc.TryGetProperty("displayName", out var dn))
                payload["location"] = dn.GetString();
            else
                payload["location"] = loc.GetString();
        }

        if (input.TryGetProperty("body", out var body))
        {
            if (body.ValueKind == JsonValueKind.Object && body.TryGetProperty("content", out var c))
                payload["body"] = c.GetString();
            else
                payload["body"] = body.GetString();
        }

        if (input.TryGetProperty("isAllDay", out var ad))
            payload["isAllDay"] = ad.GetBoolean();

        return await PostAsync("/api/calendar/events", payload);
    }

    public async Task DeleteEventAsync(string eventId)
    {
        await DeleteAsync($"/api/calendar/{Uri.EscapeDataString(eventId)}");
    }

    // ── HTTP helpers (same pattern as BridgeMailProvider) ────────────────

    private async Task<JsonElement> GetAsync(string path)
    {
        path = AppendAccountParam(path);
        var request = new HttpRequestMessage(HttpMethod.Get, _baseUrl + path);
        AddAuthHeader(request, "GET", path);
        var response = await _client.SendAsync(request);
        return await HandleResponseAsync(response);
    }

    private async Task<JsonElement?> PostAsync(string path, JsonObject payload)
    {
        path = AppendAccountParam(path);
        var request = new HttpRequestMessage(HttpMethod.Post, _baseUrl + path);
        request.Content = new StringContent(payload.ToJsonString(), Encoding.UTF8, "application/json");
        AddAuthHeader(request, "POST", path);
        var response = await _client.SendAsync(request);
        return await HandleResponseAsync(response);
    }

    private async Task DeleteAsync(string path)
    {
        path = AppendAccountParam(path);
        var request = new HttpRequestMessage(HttpMethod.Delete, _baseUrl + path);
        AddAuthHeader(request, "DELETE", path);
        var response = await _client.SendAsync(request);
        await HandleResponseAsync(response);
    }

    private string AppendAccountParam(string path)
    {
        if (string.IsNullOrEmpty(_bridgeAccount)) return path;
        var separator = path.Contains('?') ? "&" : "?";
        return $"{path}{separator}account={Uri.EscapeDataString(_bridgeAccount)}";
    }

    private void AddAuthHeader(HttpRequestMessage request, string method, string path)
    {
        if (!string.IsNullOrEmpty(_secret))
        {
            var ts = DateTimeOffset.UtcNow.ToUnixTimeSeconds().ToString();
            var nonce = Convert.ToHexString(
                System.Security.Cryptography.RandomNumberGenerator.GetBytes(16));
            var message = $"{method}|{path}|{ts}|{nonce}";

            using var hmac = new System.Security.Cryptography.HMACSHA256(
                Encoding.UTF8.GetBytes(_secret));
            var hash = hmac.ComputeHash(Encoding.UTF8.GetBytes(message));
            request.Headers.Add("X-Bridge-Auth",
                $"hmac={Convert.ToBase64String(hash)},ts={ts},nonce={nonce}");
        }
    }

    private static async Task<JsonElement> HandleResponseAsync(HttpResponseMessage response)
    {
        var json = await response.Content.ReadAsStringAsync();
        if (!response.IsSuccessStatusCode)
        {
            try
            {
                var errorDoc = JsonDocument.Parse(json);
                if (errorDoc.RootElement.TryGetProperty("message", out var msg))
                    throw new InvalidOperationException($"Bridge error ({response.StatusCode}): {msg.GetString()}");
            }
            catch (JsonException) { }
            throw new InvalidOperationException($"Bridge request failed ({response.StatusCode}): {json}");
        }
        if (string.IsNullOrEmpty(json)) return default;
        return JsonDocument.Parse(json).RootElement.Clone();
    }
}
