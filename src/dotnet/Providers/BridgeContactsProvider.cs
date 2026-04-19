using System.Text;
using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// IContactsProvider implementation that routes operations through the COM Bridge.
///
/// WHY THIS CLASS: same rationale as BridgeMailProvider — when an enterprise blocks
/// Graph API, contacts search goes through the COM Bridge server instead.
///
/// SEARCH SCOPE:
///   The bridge searches personal contacts, resolves aliases via CreateRecipient,
///   and iterates the GAL AddressEntries. Results are merged and deduplicated by SMTP
///   email on the bridge side.
/// </summary>
public class BridgeContactsProvider : IContactsProvider
{
    private readonly HttpClient _client;
    private readonly string _baseUrl;
    private readonly string _secret;
    private readonly string? _bridgeAccount;

    public BridgeContactsProvider(string bridgeUrl, string bridgeSecret, string? bridgeAccount = null)
    {
        _baseUrl = bridgeUrl.TrimEnd('/');
        _secret = bridgeSecret;
        _bridgeAccount = bridgeAccount;
        _client = new HttpClient();
    }

    public async Task<List<JsonElement>> SearchContactsAsync(string query, int top = 25)
    {
        var url = $"/api/contacts/search?query={Uri.EscapeDataString(query)}&top={top}";
        var result = await GetAsync(url);

        // WHY convert JsonElement array to List<JsonElement>:
        // The IContactsProvider interface returns List<JsonElement> (matching Graph provider).
        // The bridge returns a JSON array. We convert here.
        var list = new List<JsonElement>();
        if (result.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in result.EnumerateArray())
                list.Add(item.Clone());
        }
        return list;
    }

    private async Task<JsonElement> GetAsync(string path)
    {
        path = AppendAccountParam(path);
        var request = new HttpRequestMessage(HttpMethod.Get, _baseUrl + path);
        AddAuthHeader(request, "GET", path);
        var response = await _client.SendAsync(request);
        return await HandleResponseAsync(response);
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
