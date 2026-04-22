using System.Text.Json;

namespace Microsoft.M365Tool.Common.Errors;

/// <summary>
/// Base class for all outlook-cli errors.
///
/// WHY CUSTOM EXCEPTION TYPES (not just Exception or InvalidOperationException):
///   1. Each error type provides structured fields: userMessage, suggestedAction, technicalDetail.
///      This lets the CLI show user-friendly messages by default and detailed info with --verbose.
///   2. Error codes (AUTH_NO_TOKEN, GRAPH_THROTTLED, etc.) enable programmatic error handling
///      in scripts and integration tests — callers can check result.code without parsing messages.
///   3. SuggestedAction gives users actionable remediation without reading docs. Most CLI errors
///      can be fixed by the user (re-login, check config, wait and retry), so we tell them how.
///   4. Typed exceptions let catch blocks handle categories differently — e.g., AuthException
///      triggers token cache clearing, GraphApiException checks status codes for retry logic.
///
/// CROSS-RUNTIME ALIGNMENT (src/node/errors.js):
///   Error codes (e.g., AUTH_TOKEN_EXPIRED, GRAPH_THROTTLED, PERMISSION_SCOPE_FORBIDDEN)
///   are identical between the C# and Node.js implementations. Scripts that parse JSON
///   error output (via --format json) work the same regardless of which runtime produced
///   the error. Factory methods (TokenExpired, NoToken, etc.) correspond 1:1 with their
///   Node.js equivalents (AuthError.tokenExpired, AuthError.noToken).
///
/// WHY ErrorFormatter SEPARATES code/message/detail:
///   Text mode shows just message + suggestedAction (minimal, clean terminal output).
///   JSON mode includes the code field so scripts can switch on it.
///   --verbose mode adds technicalDetail and graphRequestId for debugging.
///   This three-tier approach avoids overwhelming users while still providing full info when needed.
/// </summary>
public class OutlookCliException : Exception
{
    public string Code { get; }
    public string SuggestedAction { get; }
    public string TechnicalDetail { get; }

    public OutlookCliException(string message, string code = "UNKNOWN_ERROR",
        string suggestedAction = "", string technicalDetail = "", Exception? innerException = null)
        : base(message, innerException)
    {
        Code = code;
        SuggestedAction = suggestedAction;
        TechnicalDetail = technicalDetail;
    }
}

/// <summary>
/// Authentication errors — token expired, cache corrupt, re-login needed.
/// Corresponds to AuthError in src/node/errors.js.
/// </summary>
public class AuthException : OutlookCliException
{
    public AuthException(string message, string code = "AUTH_ERROR",
        string suggestedAction = "", string technicalDetail = "", Exception? inner = null)
        : base(message, code, suggestedAction, technicalDetail, inner) { }

    public static AuthException TokenExpired(string account) =>
        new($"Authentication expired for account \"{account}\".",
            "AUTH_TOKEN_EXPIRED",
            $"Run `outlook-cli auth login --account {account}` to re-authenticate.",
            "Refresh token has expired or been revoked.");

    public static AuthException CacheCorrupt(string account, Exception? inner = null) =>
        new($"Could not decrypt token cache for \"{account}\".",
            "AUTH_CACHE_CORRUPT",
            $"Run `outlook-cli auth login --account {account}` to re-authenticate.",
            inner?.Message ?? "Cache decryption failed.", inner);

    public static AuthException NoToken(string account) =>
        new($"No valid token for account \"{account}\".",
            "AUTH_NO_TOKEN",
            $"Run `outlook-cli auth login --account {account}` to authenticate.");

    public static AuthException NoClientId() =>
        new("No client ID configured.",
            "AUTH_NO_CLIENT_ID",
            "Provide --client-id, set OUTLOOK_CLI_CLIENT_ID env var, or run `outlook-cli account add`.");
}

/// <summary>
/// Graph API errors — 4xx/5xx from Microsoft Graph.
/// Corresponds to GraphApiError in src/node/errors.js.
///
/// WHY StatusCode as a property: retry logic in GraphClient checks the HTTP status
/// code to decide behavior — 401 clears cache + retries, 429 waits Retry-After,
/// 5xx retries with backoff. A typed property avoids parsing the message string.
///
/// WHY GraphRequestId: Microsoft support requires the x-ms-request-id header value
/// from Graph API error responses. Including it in the exception lets --verbose mode
/// display it for user bug reports.
/// </summary>
public class GraphApiException : OutlookCliException
{
    public int StatusCode { get; }
    public string? GraphRequestId { get; }

    public GraphApiException(string message, int statusCode, string code = "GRAPH_API_ERROR",
        string suggestedAction = "", string technicalDetail = "", string? graphRequestId = null)
        : base(message, code, suggestedAction, technicalDetail)
    {
        StatusCode = statusCode;
        GraphRequestId = graphRequestId;
    }

    /// <summary>
    /// Factory for Graph API errors from HTTP status codes.
    /// WHY a factory (not constructor): the status code determines the error message,
    /// suggested action, and error code. A switch expression centralizes all the
    /// user-facing error text in one place — no scattered error strings in callers.
    /// </summary>
    public static GraphApiException FromStatusCode(int statusCode, string endpoint, string? detail = null)
    {
        return statusCode switch
        {
            401 => new("Authentication failed — your token may be expired.", statusCode,
                "GRAPH_AUTH_FAILED", "Run `outlook-cli auth login` to re-authenticate.", detail ?? ""),
            403 => new($"Permission denied for {endpoint}.", statusCode,
                "GRAPH_FORBIDDEN", "Check that your Azure App Registration has the required API permissions.", detail ?? ""),
            404 => new($"Resource not found: {endpoint}.", statusCode,
                "GRAPH_NOT_FOUND", "Verify the message ID or folder name is correct.", detail ?? ""),
            429 => new("Rate limited by Microsoft Graph API.", statusCode,
                "GRAPH_THROTTLED", "Wait a moment and try again. The CLI will auto-retry.", detail ?? ""),
            503 => new("Microsoft Graph API is temporarily unavailable.", statusCode,
                "GRAPH_UNAVAILABLE", "Wait a few minutes and try again.", detail ?? ""),
            _ => new($"Graph API error ({statusCode}): {detail ?? "Unknown error"}", statusCode,
                "GRAPH_API_ERROR", "", detail ?? ""),
        };
    }
}

/// <summary>
/// Configuration errors — invalid config, schema mismatch, missing file.
/// Corresponds to ConfigError in src/node/errors.js.
/// </summary>
public class ConfigException : OutlookCliException
{
    public ConfigException(string message, string code = "CONFIG_ERROR",
        string suggestedAction = "", string technicalDetail = "", Exception? inner = null)
        : base(message, code, suggestedAction, technicalDetail, inner) { }

    public static ConfigException AccountNotFound(string alias) =>
        new($"Account \"{alias}\" not found.",
            "CONFIG_ACCOUNT_NOT_FOUND",
            "Run `outlook-cli account list` to see available accounts, or `outlook-cli account add` to create one.");

    public static ConfigException NoAccountConfigured() =>
        new("No account configured.",
            "CONFIG_NO_ACCOUNT",
            "Run `outlook-cli account add <alias> --client-id <id>` to set up your first account.");

    public static ConfigException SchemaVersionMismatch(string file, int fileVersion, int currentVersion)
    {
        bool newer = fileVersion > currentVersion;
        return new(
            newer
                ? $"{file} has schema version {fileVersion} but this binary only supports up to {currentVersion}."
                : $"{file} has outdated schema version {fileVersion} (current: {currentVersion}).",
            newer ? "CONFIG_TOO_NEW" : "CONFIG_TOO_OLD",
            newer
                ? "Please upgrade your outlook-cli binary to the latest version."
                : "Run `outlook-cli upgrade` to migrate your configuration files.");
    }
}

/// <summary>
/// Permission errors — scope not granted or send_to whitelist violation.
/// Corresponds to PermissionError in src/node/errors.js.
///
/// WHY SEPARATE FROM AuthException: auth errors mean `you need to log in again.''
/// Permission errors mean `you're logged in but not allowed to do this.'' The
/// distinction matters for error handling — auth errors trigger re-login flows,
/// permission errors require config changes in accounts.json.
/// </summary>
public class PermissionException : OutlookCliException
{
    public PermissionException(string message, string code = "PERMISSION_ERROR",
        string suggestedAction = "", string technicalDetail = "")
        : base(message, code, suggestedAction, technicalDetail) { }

    public static PermissionException ScopeForbidden(string scope, string account) =>
        new($"The \"{scope}\" permission is forbidden for account \"{account}\".",
            "PERMISSION_SCOPE_FORBIDDEN",
            $"Update permissions in accounts.json to allow \"{scope}\" for this account.");

    public static PermissionException RecipientBlocked(IEnumerable<string> blocked, string account) =>
        new($"Cannot send to: {string.Join(", ", blocked)} — not in the send_to whitelist for account \"{account}\".",
            "PERMISSION_RECIPIENT_BLOCKED",
            "Add the recipient to the \"send_to\" list in accounts.json.");

    public static PermissionException SecurityViolation(IEnumerable<string> scopes) =>
        new($"SECURITY: Token contains dangerous scope(s): {string.Join(", ", scopes)}",
            "PERMISSION_SECURITY_VIOLATION",
            "These scopes are forbidden. Revoke the token and reconfigure your Azure App Registration.");
}

/// <summary>
/// Input validation errors — missing args, invalid formats.
/// Corresponds to InputError in src/node/errors.js.
/// </summary>
public class InputException : OutlookCliException
{
    public InputException(string message, string code = "INPUT_ERROR",
        string suggestedAction = "", string technicalDetail = "")
        : base(message, code, suggestedAction, technicalDetail) { }

    public static InputException MissingArg(string argName, string? context = null) =>
        new($"{argName} is required{(context != null ? $" ({context})" : "")}.",
            "INPUT_MISSING_ARG",
            $"Provide {argName} as a positional argument or in --input JSON file.");
}

/// <summary>
/// Formats errors for terminal or JSON output.
///
/// WHY A SEPARATE FORMATTER (not ToString overrides on each exception):
///   The same exception needs different representations depending on context —
///   text for terminal, JSON for scripts, verbose for debugging. Putting format
///   logic on the exception classes would violate single responsibility and make
///   it harder to add new output formats (e.g., markdown for issue templates).
/// </summary>
public static class ErrorFormatter
{
    public static string FormatText(Exception error, bool verbose = false)
    {
        var lines = new List<string>();

        if (error is OutlookCliException oce)
        {
            lines.Add($"❌ {oce.Message}");
            if (!string.IsNullOrEmpty(oce.SuggestedAction))
                lines.Add($"   Fix: {oce.SuggestedAction}");
            if (verbose && !string.IsNullOrEmpty(oce.TechnicalDetail))
                lines.Add($"   Details: {oce.TechnicalDetail}");
            if (verbose && error is GraphApiException gae && !string.IsNullOrEmpty(gae.GraphRequestId))
                lines.Add($"   Graph Request ID: {gae.GraphRequestId}");
        }
        else
        {
            lines.Add($"❌ {error.Message}");
            if (verbose && error.StackTrace != null)
                lines.Add($"   Stack: {error.StackTrace}");
        }

        return string.Join(Environment.NewLine, lines);
    }

    public static string FormatJson(Exception error)
    {
        using var stream = new System.IO.MemoryStream();
        using var writer = new Utf8JsonWriter(stream, new JsonWriterOptions { Indented = true });
        writer.WriteStartObject();
        writer.WriteBoolean("error", true);

        if (error is OutlookCliException oce)
        {
            writer.WriteString("code", oce.Code);
            writer.WriteString("message", oce.Message);
            if (!string.IsNullOrEmpty(oce.SuggestedAction))
                writer.WriteString("suggestedAction", oce.SuggestedAction);
        }
        else
        {
            writer.WriteString("code", "UNKNOWN_ERROR");
            writer.WriteString("message", error.Message);
        }

        writer.WriteEndObject();
        writer.Flush();
        return System.Text.Encoding.UTF8.GetString(stream.ToArray());
    }
}
