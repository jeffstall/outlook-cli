/// <summary>
/// Microsoft Graph API HTTP client.
///
/// Wraps the Graph REST API (https://graph.microsoft.com/v1.0) with:
///   - Automatic token acquisition via MSAL (silent → cached → refresh)
///   - Token validation (defense-in-depth scope check on every request)
///   - 401 retry (token expired mid-request → clear cache, re-acquire, retry)
///   - 429 rate-limit handling (respect Retry-After header)
///   - Pagination support (follow @odata.nextLink)
///   - Delegate access (/users/{email} instead of /me when --as is used)
///
/// All Graph API service classes (MailService, CalendarService, ContactsService) use this client.
/// They call client.GetAsync/PostAsync/PatchAsync/DeleteAsync with Graph API paths, and the client
/// handles authentication, retries, and error formatting.
/// </summary>

using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using Microsoft.M365Tool.Cli;
using Microsoft.Identity.Client;
using Microsoft.M365Tool.Cli.Auth;
using Microsoft.M365Tool.Common.Errors;
using Microsoft.M365Tool.Common.Security;
using Microsoft.M365Tool.Cli.Security;

namespace Microsoft.M365Tool.Cli.Graph;

public class GraphClient
{
    private const string GraphBase = "https://graph.microsoft.com/v1.0";

    private readonly IPublicClientApplication _msalClient;
    private readonly string _accountAlias;
    private readonly string? _delegateFor;
    private readonly HttpClient _httpClient;
    private readonly Accounts.AccountConfig? _accountConfig;

    private string? _cachedToken;  // In-memory token cache (avoids disk reads on every call)
    private long _tokenExpiry;     // Epoch ms when cached token expires

    private GraphClient(IPublicClientApplication msalClient, string accountAlias, string? delegateFor, Accounts.AccountConfig? accountConfig = null)
    {
        _msalClient = msalClient;
        _accountAlias = accountAlias;
        _delegateFor = delegateFor;
        _accountConfig = accountConfig;
        _httpClient = new HttpClient();
    }

    /// <summary>
    /// Create an authenticated Graph API client for a specific account.
    /// </summary>
    /// <param name="accountAlias">Account nickname (matches the encrypted cache file).</param>
    /// <param name="config">Account config from accounts.json (clientId, tenantId).</param>
    /// <param name="delegateFor">Email address for delegate access. When set, all API calls
    /// target /users/{email}/ instead of /me/. Requires the mailbox owner to have granted
    /// delegate permissions.</param>
    public static GraphClient CreateGraphClient(
        string accountAlias, Accounts.AccountConfig config, string? delegateFor = null)
    {
        var msalClient = MsalClientFactory.CreateMsalClient(
            accountAlias, config.ClientId, config.TenantId);

        return new GraphClient(msalClient, accountAlias, delegateFor, config);
    }

    /// <summary>
    /// Get the base user path for Graph API requests.
    ///
    /// This is the key mechanism for delegate access:
    ///   - Own account: /me (default)
    ///   - Delegate:    /users/fred%40example.com
    ///
    /// All graph API services (MailService, CalendarService, ContactsService) prepend this
    /// to their endpoint paths. Microsoft Graph handles permission enforcement
    /// server-side — if you don't have delegate access, you get 403.
    /// </summary>
    public string UserPath =>
        !string.IsNullOrEmpty(_delegateFor)
            ? $"/users/{Uri.EscapeDataString(_delegateFor)}"
            : "/me";

    /// <summary>
    /// Get a valid access token, refreshing if needed.
    ///
    /// Token lifecycle:
    ///   1. Check in-memory cache (fast path — no disk I/O)
    ///   2. If expired, call MSAL AcquireTokenSilently (may refresh via network)
    ///   3. Validate token scopes (defense-in-depth — reject if Mail.Send present)
    ///   4. Cache the new token in memory with 1-minute buffer before expiry
    /// </summary>
    /// <exception cref="InvalidOperationException">If no valid token exists (user must re-authenticate).</exception>
    public async Task<string> GetTokenAsync()
    {
        var now = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();

        // Use cached token if it's still valid (with 60s safety buffer)
        if (_cachedToken != null && now < _tokenExpiry - 60_000)
            return _cachedToken;

        try
        {
            var result = await MsalClientFactory.AcquireTokenSilently(_msalClient, _accountConfig);
            if (result == null)
                throw AuthException.NoToken(_accountAlias);

            // Defense-in-depth: validate scopes on every token acquisition.
            TokenValidator.ValidateTokenScopes(result);

            _cachedToken = result.AccessToken;
            _tokenExpiry = result.ExpiresOn.ToUnixTimeMilliseconds();
            return _cachedToken;
        }
        catch (OutlookCliException) { throw; } // Already a typed error
        catch (MsalUiRequiredException)
        {
            throw AuthException.TokenExpired(_accountAlias);
        }
        catch (MsalServiceException ex) when (ex.ErrorCode == "invalid_grant")
        {
            throw AuthException.TokenExpired(_accountAlias);
        }
        catch (HttpRequestException ex)
        {
            throw new AuthException(
                $"Network error while refreshing token for \"{_accountAlias}\".",
                "AUTH_NETWORK_ERROR",
                "Check your internet connection and try again.",
                ex.Message, ex);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            throw new AuthException(
                $"Could not acquire token for \"{_accountAlias}\".",
                "AUTH_ERROR",
                $"Run `outlook-cli auth login --account {_accountAlias}` to re-authenticate.",
                ex.Message, ex);
        }
    }

    /// <summary>Make a GET request to the Graph API.</summary>
    public async Task<JsonElement?> GetAsync(string path, Dictionary<string, string>? headers = null)
    {
        return await RequestAsync("GET", path, null, headers);
    }

    /// <summary>Make a POST request to the Graph API.</summary>
    /// <param name="path">Graph API path.</param>
    /// <param name="bodyJson">Pre-serialized JSON body, or null for no body.</param>
    /// <param name="headers">Additional headers.</param>
    public async Task<JsonElement?> PostAsync(string path, string? bodyJson, Dictionary<string, string>? headers = null)
    {
        return await RequestAsync("POST", path, bodyJson, headers);
    }

    /// <summary>Make a PATCH request to the Graph API.</summary>
    /// <param name="path">Graph API path.</param>
    /// <param name="bodyJson">Pre-serialized JSON body.</param>
    /// <param name="headers">Additional headers.</param>
    public async Task<JsonElement?> PatchAsync(string path, string bodyJson, Dictionary<string, string>? headers = null)
    {
        return await RequestAsync("PATCH", path, bodyJson, headers);
    }

    /// <summary>Make a DELETE request to the Graph API.</summary>
    public async Task<JsonElement?> DeleteAsync(string path, Dictionary<string, string>? headers = null)
    {
        return await RequestAsync("DELETE", path, null, headers);
    }

    /// <summary>Upload binary content via PUT (for file uploads).</summary>
    /// <param name="path">Graph API path.</param>
    /// <param name="content">Raw byte content.</param>
    /// <param name="contentType">MIME type.</param>
    public async Task<JsonElement?> PutBytesAsync(string path, byte[] content, string contentType)
    {
        var url = path.StartsWith("http") ? path : $"{GraphBase}{path}";
        var token = await GetTokenAsync();

        using var request = new HttpRequestMessage(HttpMethod.Put, url);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        request.Content = new ByteArrayContent(content);
        request.Content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue(contentType);

        var response = await _httpClient.SendAsync(request);

        if (response.StatusCode == HttpStatusCode.NoContent)
            return null;

        var responseContent = await response.Content.ReadAsStringAsync();
        if (!response.IsSuccessStatusCode)
        {
            JsonElement? errorBody = null;
            try { errorBody = JsonDocument.Parse(responseContent).RootElement; } catch { }
            throw GraphApiException.FromStatusCode((int)response.StatusCode, path);
        }

        return JsonDocument.Parse(responseContent).RootElement;
    }

    /// <summary>Download raw bytes from a Graph API path (for file downloads).</summary>
    public async Task<byte[]> GetBytesAsync(string path)
    {
        var url = path.StartsWith("http") ? path : $"{GraphBase}{path}";
        var token = await GetTokenAsync();

        using var request = new HttpRequestMessage(HttpMethod.Get, url);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

        var response = await _httpClient.SendAsync(request);

        if (!response.IsSuccessStatusCode)
        {
            throw GraphApiException.FromStatusCode((int)response.StatusCode, path);
        }

        return await response.Content.ReadAsByteArrayAsync();
    }

    /// <summary>
    /// Core HTTP request method with retry logic.
    ///
    /// Retry behavior:
    ///   - 401 Unauthorized → Clear token cache, re-acquire, retry (token may have expired)
    ///   - 429 Too Many Requests → Wait for Retry-After seconds, then retry
    ///   - Other errors → Throw immediately (no retry)
    /// </summary>
    /// <param name="method">HTTP method (GET, POST, PATCH, DELETE).</param>
    /// <param name="path">Graph API path (e.g., /me/messages) or full URL.</param>
    /// <param name="bodyJson">Pre-serialized JSON body, or null.</param>
    /// <param name="extraHeaders">Additional headers (e.g., Prefer header for timezone).</param>
    /// <param name="maxRetries">Maximum number of retries (default: 2).</param>
    private async Task<JsonElement?> RequestAsync(
        string method, string path, string? bodyJson,
        Dictionary<string, string>? extraHeaders = null, int maxRetries = 2)
    {
        // Support both relative paths (/me/messages) and full URLs (@odata.nextLink)
        var url = path.StartsWith("http") ? path : $"{GraphBase}{path}";

        for (int attempt = 0; attempt <= maxRetries; attempt++)
        {
            var token = await GetTokenAsync();

            using var request = new HttpRequestMessage(new HttpMethod(method), url);
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

            if (extraHeaders != null)
            {
                foreach (var (key, value) in extraHeaders)
                    request.Headers.TryAddWithoutValidation(key, value);
            }

            if (bodyJson != null)
            {
                request.Content = new StringContent(bodyJson, Encoding.UTF8, "application/json");
            }

            HttpResponseMessage response;
            try
            {
                response = await _httpClient.SendAsync(request);
            }
            catch (HttpRequestException ex)
            {
                throw new GraphApiException(
                    "Cannot reach Microsoft Graph API — check your internet connection.",
                    0, "GRAPH_NETWORK_ERROR",
                    "Check your network connection and try again.",
                    ex.Message);
            }
            catch (TaskCanceledException ex) when (!ex.CancellationToken.IsCancellationRequested)
            {
                throw new GraphApiException(
                    "Request to Microsoft Graph API timed out.",
                    0, "GRAPH_TIMEOUT",
                    "Check your network connection and try again.",
                    ex.Message);
            }

            // 401 = token expired between GetTokenAsync() and the request arriving.
            if (response.StatusCode == HttpStatusCode.Unauthorized && attempt < maxRetries)
            {
                _cachedToken = null;
                _tokenExpiry = 0;
                continue;
            }

            // 429 = Microsoft Graph rate limiting.
            if (response.StatusCode == HttpStatusCode.TooManyRequests && attempt < maxRetries)
            {
                var retryAfterStr = response.Headers.RetryAfter?.Delta?.TotalSeconds.ToString()
                    ?? response.Headers.GetValues("Retry-After").FirstOrDefault() ?? "5";
                var retryAfter = int.TryParse(retryAfterStr, out var r) ? r : 5;
                Console.Error.WriteLine($"Rate limited. Waiting {retryAfter}s...");
                await Task.Delay(retryAfter * 1000);
                continue;
            }

            // 204 No Content = success with no body (e.g., send, delete operations)
            if (response.StatusCode == HttpStatusCode.NoContent)
                return null;

            var responseContent = await response.Content.ReadAsStringAsync();
            JsonElement? responseBody = null;

            try
            {
                if (!string.IsNullOrEmpty(responseContent))
                    responseBody = JsonSerializer.Deserialize(responseContent, OutlookCliJsonContext.Default.JsonElement);
            }
            catch
            {
                // Response isn't valid JSON
            }

            if (!response.IsSuccessStatusCode)
            {
                var detail = "Graph API error: " + (int)response.StatusCode + " " + response.ReasonPhrase;
                string? graphRequestId = null;

                if (responseBody.HasValue &&
                    responseBody.Value.TryGetProperty("error", out var errorObj))
                {
                    if (errorObj.TryGetProperty("message", out var msgProp))
                        detail = msgProp.GetString() ?? detail;
                    if (errorObj.TryGetProperty("innerError", out var inner) &&
                        inner.TryGetProperty("request-id", out var reqId))
                        graphRequestId = reqId.GetString();
                }

                var apiEx = GraphApiException.FromStatusCode(
                    (int)response.StatusCode, path, detail);
                throw apiEx;
            }

            return responseBody;
        }

        throw new GraphApiException("Max retries exceeded for Graph API request.",
            0, "GRAPH_MAX_RETRIES", "Try again later.", $"Path: {path}");
    }

    /// <summary>
    /// Fetch all pages of a paginated Graph API response.
    ///
    /// Microsoft Graph returns paginated results with @odata.nextLink.
    /// This method follows those links to collect all results.
    /// </summary>
    /// <param name="path">Initial Graph API path.</param>
    /// <param name="headers">Optional request headers.</param>
    /// <param name="maxPages">Maximum pages to fetch (default: 10).</param>
    /// <returns>All values from all pages as a list of JsonElements.</returns>
    public async Task<List<JsonElement>> GetAllPagesAsync(
        string path, Dictionary<string, string>? headers = null, int maxPages = 10)
    {
        var allValues = new List<JsonElement>();
        string? nextUrl = path;

        for (int page = 0; page < maxPages && nextUrl != null; page++)
        {
            var response = await GetAsync(nextUrl, headers);
            if (response == null) break;

            if (response.Value.TryGetProperty("value", out var valueArray) &&
                valueArray.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in valueArray.EnumerateArray())
                    allValues.Add(item.Clone());
            }

            // @odata.nextLink is a full URL for the next page of results
            if (response.Value.TryGetProperty("@odata.nextLink", out var nextLink))
                nextUrl = nextLink.GetString();
            else
                break; // No more pages
        }

        return allValues;
    }
}
