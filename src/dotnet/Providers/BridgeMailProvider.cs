using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// IMailProvider implementation that routes operations through the COM Bridge.
///
/// WHY THIS CLASS:
///   When an account is configured with provider: "bridge", the CLI can't use
///   Graph API (typically because the enterprise blocks Azure AD app registration).
///   Instead, it sends HTTP requests to the COM Bridge server (outlook-bridge.exe)
///   running on a machine with Outlook Desktop installed.
///
/// WHY HTTP (not named pipes, shared memory, etc.):
///   The bridge runs on Machine A (has Outlook), the CLI on Machine B (developer box,
///   Linux, Docker, WSL2). HTTP works across all these scenarios. Application-layer
///   encryption (HMAC + AES-256-GCM) provides security without TLS certificate management.
///
/// WHY SHARED HttpClient:
///   HttpClient is designed to be reused (connection pooling, DNS caching).
///   Creating a new HttpClient per request causes socket exhaustion on high-traffic systems.
///   The bridge client is low-traffic, but following the pattern prevents future issues.
///
/// AUTHENTICATION:
///   Each request includes an X-Bridge-Auth header with HMAC-SHA256 signature,
///   timestamp, and nonce. This is computed by BridgeSecurity.CreateAuthHeader().
///   The bridge verifies the HMAC and checks timestamp/nonce for replay protection.
/// </summary>
public class BridgeMailProvider : IMailProvider
{
    private readonly HttpClient _client;
    private readonly string _baseUrl;
    private readonly string _secret;
    private readonly string? _bridgeAccount;

    /// <summary>
    /// WHY bridgeUrl and bridgeSecret as constructor params:
    ///   These come from AccountConfig (accounts.json), set when the user configures
    ///   a bridge-backed account. Each account can point to a different bridge server.
    /// WHY bridgeAccount: for multi-store routing, this is the account alias
    ///   in bridge.json's accounts map. When set, appends ?account= to all requests
    ///   so the bridge routes to the correct Outlook store.
    /// </summary>
    public BridgeMailProvider(string bridgeUrl, string bridgeSecret, string? bridgeAccount = null)
    {
        _baseUrl = bridgeUrl.TrimEnd('/');
        _secret = bridgeSecret;
        _bridgeAccount = bridgeAccount;
        _client = new HttpClient();
    }

    // ── Listing & Search ──────────────────────────────────────────────

    public async Task<(JsonElement? Messages, bool HasNextLink)> ListMessagesAsync(
        string folder = "Inbox", int top = 25, bool unreadOnly = false, int skip = 0)
    {
        var url = $"/api/mail/list?folder={Uri.EscapeDataString(folder)}&top={top}&skip={skip}";
        var result = await GetAsync(url);

        // WHY hasMore (not @odata.nextLink): the bridge uses a simpler pagination model
        // than Graph API. We convert to the same HasNextLink boolean the CLI expects.
        bool hasMore = result.TryGetProperty("hasMore", out var hm) && hm.GetBoolean();

        // WHY extract "value" array: the bridge wraps messages in { "value": [...] }
        // matching Graph API shape. The CLI output formatter expects a raw JSON array,
        // not the wrapper object. Without this extraction, MailList renders "No messages found."
        var messages = result.TryGetProperty("value", out var val) ? val : result;
        return (messages, hasMore);
    }

    public async Task<JsonElement?> GetMessageAsync(string messageId, bool preferPlainText = false)
    {
        return await GetAsync($"/api/mail/{Uri.EscapeDataString(messageId)}");
    }

    public async Task<(JsonElement? Messages, bool HasNextLink)> SearchMessagesAsync(
        string query, int top = 25, int skip = 0)
    {
        var url = $"/api/mail/search?query={Uri.EscapeDataString(query)}&top={top}&skip={skip}";
        var result = await GetAsync(url);
        bool hasMore = result.TryGetProperty("hasMore", out var hm) && hm.GetBoolean();
        var messages = result.TryGetProperty("value", out var val) ? val : result;
        return (messages, hasMore);
    }

    public async Task<JsonElement?> ListFoldersAsync()
    {
        return await GetAsync("/api/mail/folders");
    }

    // ── Draft Operations ──────────────────────────────────────────────

    public async Task<JsonElement?> CreateDraftAsync(string draftJson)
    {
        // WHY parse and re-serialize: the draftJson from the CLI may have Graph API field names
        // (toRecipients, etc.). We extract the fields the bridge expects (to, subject, body).
        // This is a translation layer between Graph API JSON shape and bridge JSON shape.
        var input = JsonDocument.Parse(draftJson).RootElement;

        var bridgeBody = new JsonObject();

        // Extract "to" from either flat string or Graph API toRecipients array
        if (input.TryGetProperty("to", out var to))
            bridgeBody["to"] = to.GetString();
        else if (input.TryGetProperty("toRecipients", out var toRecipients))
            bridgeBody["to"] = ExtractRecipients(toRecipients);

        if (input.TryGetProperty("subject", out var subj))
            bridgeBody["subject"] = subj.GetString();

        if (input.TryGetProperty("body", out var body))
        {
            if (body.ValueKind == JsonValueKind.Object)
            {
                bridgeBody["body"] = body.TryGetProperty("content", out var c) ? c.GetString() : "";
                bridgeBody["contentType"] = body.TryGetProperty("contentType", out var ct) ? ct.GetString() : "text";
            }
            else
            {
                bridgeBody["body"] = body.GetString();
            }
        }

        if (input.TryGetProperty("ccRecipients", out var ccR))
            bridgeBody["cc"] = ExtractRecipients(ccR);
        if (input.TryGetProperty("bccRecipients", out var bccR))
            bridgeBody["bcc"] = ExtractRecipients(bccR);

        return await PostAsync("/api/mail/draft", bridgeBody);
    }

    public async Task<JsonElement?> CreateReplyDraftAsync(
        string messageId, string? body = null, string contentType = "Text", bool replyAll = false)
    {
        var payload = new JsonObject { ["body"] = body, ["contentType"] = contentType, ["replyAll"] = replyAll };
        return await PostAsync($"/api/mail/{Uri.EscapeDataString(messageId)}/reply", payload);
    }

    public async Task<JsonElement?> CreateForwardDraftAsync(
        string messageId, string to, string? comment = null)
    {
        var payload = new JsonObject { ["to"] = to, ["comment"] = comment };
        return await PostAsync($"/api/mail/{Uri.EscapeDataString(messageId)}/forward", payload);
    }

    // ── Message Actions ───────────────────────────────────────────────

    public async Task<JsonElement?> SendDraftAsync(string messageId)
    {
        return await PostAsync($"/api/mail/{Uri.EscapeDataString(messageId)}/send", new JsonObject());
    }

    public async Task<JsonElement?> MoveMessageAsync(string messageId, string folderNameOrId)
    {
        var payload = new JsonObject { ["folder"] = folderNameOrId };
        return await PostAsync($"/api/mail/{Uri.EscapeDataString(messageId)}/move", payload);
    }

    public async Task<JsonElement?> FlagMessageAsync(string messageId, bool flagged)
    {
        var payload = new JsonObject { ["flagged"] = flagged };
        return await PostAsync($"/api/mail/{Uri.EscapeDataString(messageId)}/flag", payload);
    }

    public async Task<JsonElement?> MarkReadAsync(string messageId, bool isRead)
    {
        var payload = new JsonObject { ["isRead"] = isRead };
        return await PostAsync($"/api/mail/{Uri.EscapeDataString(messageId)}/read", payload);
    }

    public async Task DeleteMessageAsync(string messageId)
    {
        await DeleteAsync($"/api/mail/{Uri.EscapeDataString(messageId)}");
    }

    // ── Attachments ───────────────────────────────────────────────────

    public async Task<JsonElement?> ListAttachmentsAsync(string messageId)
    {
        return await GetAsync($"/api/mail/{Uri.EscapeDataString(messageId)}/attachments");
    }

    public async Task<JsonElement?> GetAttachmentAsync(string messageId, string attachmentId)
    {
        return await GetAsync($"/api/mail/{Uri.EscapeDataString(messageId)}/attachments/{Uri.EscapeDataString(attachmentId)}");
    }

    public async Task<JsonElement?> AddAttachmentAsync(
        string messageId, string name, string contentType, string contentBytes)
    {
        var payload = new JsonObject { ["name"] = name, ["contentBytes"] = contentBytes };
        return await PostAsync($"/api/mail/{Uri.EscapeDataString(messageId)}/attachments", payload);
    }

    // ── HTTP helpers ────────────────────────────────────────────────────

    /// <summary>
    /// Send a GET request to the bridge with HMAC authentication.
    ///
    /// WHY custom HTTP helpers (not Refit or typed clients):
    ///   The bridge API is simple (few endpoints, JSON payloads). A full HTTP client
    ///   framework would add unnecessary dependency weight. These helpers handle auth
    ///   headers and error extraction in ~30 lines each.
    /// </summary>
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

        // WHY JsonObject.ToJsonString() (not JsonSerializer.Serialize):
        // JsonSerializer.Serialize requires source generators or reflection for NativeAOT.
        // JsonObject.ToJsonString() serializes without reflection, safe for NativeAOT.
        request.Content = new StringContent(
            payload.ToJsonString(), Encoding.UTF8, "application/json");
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

    /// <summary>
    /// Append ?account= or &amp;account= to the path for multi-store routing.
    /// WHY centralized here: ensures every request to the bridge includes the account
    /// parameter when configured, without modifying every individual method.
    /// </summary>
    private string AppendAccountParam(string path)
    {
        if (string.IsNullOrEmpty(_bridgeAccount)) return path;
        var separator = path.Contains('?') ? "&" : "?";
        return $"{path}{separator}account={Uri.EscapeDataString(_bridgeAccount)}";
    }

    /// <summary>
    /// Add HMAC authentication header if a secret is configured.
    /// WHY conditional: allows running without auth for local development/testing.
    /// Production deployments should always set bridgeSecret in accounts.json.
    /// </summary>
    private void AddAuthHeader(HttpRequestMessage request, string method, string path)
    {
        if (!string.IsNullOrEmpty(_secret))
        {
            // WHY import bridge security at runtime: the BridgeSecurity class is in the
            // Bridge project. We duplicate the HMAC logic here to avoid a project reference
            // from CLI → Bridge (they're separate executables).
            var ts = DateTimeOffset.UtcNow.ToUnixTimeSeconds().ToString();
            var nonce = Convert.ToHexString(
                System.Security.Cryptography.RandomNumberGenerator.GetBytes(16));
            var message = $"{method}|{path}|{ts}|{nonce}";

            using var hmac = new System.Security.Cryptography.HMACSHA256(
                Encoding.UTF8.GetBytes(_secret));
            var hash = hmac.ComputeHash(Encoding.UTF8.GetBytes(message));
            var hmacStr = Convert.ToBase64String(hash);

            request.Headers.Add("X-Bridge-Auth", $"hmac={hmacStr},ts={ts},nonce={nonce}");
        }
    }

    /// <summary>
    /// Handle bridge HTTP response — extract JSON or throw on error.
    ///
    /// WHY structured error extraction: the bridge returns { error, code, message }
    /// on failures. We extract the message for actionable error reporting in the CLI.
    /// </summary>
    private static async Task<JsonElement> HandleResponseAsync(HttpResponseMessage response)
    {
        var json = await response.Content.ReadAsStringAsync();

        if (!response.IsSuccessStatusCode)
        {
            // Try to extract structured error message
            try
            {
                var errorDoc = JsonDocument.Parse(json);
                if (errorDoc.RootElement.TryGetProperty("message", out var msg))
                    throw new InvalidOperationException(
                        $"Bridge error ({response.StatusCode}): {msg.GetString()}");
            }
            catch (JsonException) { /* Not JSON — fall through */ }

            throw new InvalidOperationException(
                $"Bridge request failed ({response.StatusCode}): {json}");
        }

        if (string.IsNullOrEmpty(json))
            return default;

        return JsonDocument.Parse(json).RootElement.Clone();
    }

    /// <summary>
    /// Extract semicolon-delimited email string from Graph API toRecipients array.
    ///
    /// WHY this conversion: Graph API uses { emailAddress: { address } } objects.
    /// Outlook COM uses semicolon-delimited strings for To/CC/BCC fields.
    /// The bridge expects the simpler format.
    /// </summary>
    private static string ExtractRecipients(JsonElement recipientsArray)
    {
        if (recipientsArray.ValueKind != JsonValueKind.Array)
            return recipientsArray.GetString() ?? "";

        var addresses = new List<string>();
        foreach (var r in recipientsArray.EnumerateArray())
        {
            if (r.TryGetProperty("emailAddress", out var ea) &&
                ea.TryGetProperty("address", out var addr))
            {
                addresses.Add(addr.GetString() ?? "");
            }
        }
        return string.Join("; ", addresses);
    }
}
