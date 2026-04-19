/// <summary>
/// Defense-in-depth token scope validator.
///
/// PURPOSE: Validates every token before use to ensure it doesn't contain
/// dangerous application-level scopes. This catches scenarios where:
///   - The App Registration was misconfigured with admin-granted Mail.ReadWrite.All
///   - A token was somehow obtained through a different flow
///   - The MSAL library behavior changes in a future version
///
/// SCOPE SECURITY MODEL:
///   FORBIDDEN:
///     Mail.ReadWrite.All → Application-level access to ALL mailboxes. NEVER allowed.
///
///   ALLOWED:
///     Mail.Send         → Direct send from own account. Allowed (with confirmation prompt).
///     Mail.Send.Shared  → Send on behalf of delegate. Allowed.
///
/// TOKEN FORMATS:
///   Work/school accounts → JWT (3-part base64 token with decodable scp claim)
///   Personal accounts    → Opaque token (not a JWT, cannot be decoded)
///   For opaque tokens, we validate via the MSAL result's scopes array instead.
/// </summary>

using System.Text;
using System.Text.Json;
using Microsoft.Identity.Client;

namespace Microsoft.M365Tool.Cli.Security;

/// <summary>
/// Result of a scope check operation.
/// </summary>
public class ScopeCheckResult
{
    /// <summary>Whether the token passed validation (no forbidden scopes found).</summary>
    public bool Valid { get; set; }
    /// <summary>List of forbidden scopes found, if any.</summary>
    public List<string>? Forbidden { get; set; }
    /// <summary>Whether the token is opaque (non-JWT, cannot decode scopes).</summary>
    public bool Opaque { get; set; }
    /// <summary>All scopes found in the token.</summary>
    public List<string> Scopes { get; set; } = new();
}

public static class TokenValidator
{
    // Mail.ReadWrite.All (application-level access to ALL mailboxes) remains forbidden.
    // Mail.Send and Mail.Send.Shared are both allowed.
    private static readonly string[] ForbiddenScopes = { "Mail.ReadWrite.All" };

    /// <summary>
    /// Decode a JWT payload without verifying the signature.
    ///
    /// We don't need signature verification because we're inspecting our OWN token's
    /// claims — we're not authenticating someone else. We just want to read the <c>scp</c>
    /// claim to check for forbidden scopes.
    /// </summary>
    /// <returns>Parsed payload as a JsonElement, or null for opaque (non-JWT) tokens.</returns>
    public static JsonElement? DecodeJwtPayload(string? token)
    {
        if (string.IsNullOrEmpty(token))
            return null;

        // JWTs have exactly 3 parts separated by dots: header.payload.signature
        var parts = token.Split('.');
        if (parts.Length != 3)
            return null; // Opaque token — personal Microsoft accounts return these

        try
        {
            // Base64url decode the payload (second part)
            var payloadBase64 = parts[1]
                .Replace('-', '+')
                .Replace('_', '/');

            // Pad to multiple of 4
            switch (payloadBase64.Length % 4)
            {
                case 2: payloadBase64 += "=="; break;
                case 3: payloadBase64 += "="; break;
            }

            var payloadBytes = Convert.FromBase64String(payloadBase64);
            var payloadJson = Encoding.UTF8.GetString(payloadBytes);
            return JsonSerializer.Deserialize(payloadJson, OutlookCliJsonContext.Default.JsonElement);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Check if any scopes in the given list are forbidden.
    /// Uses case-insensitive comparison because Microsoft may return scopes with different casing.
    /// </summary>
    private static List<string> FindForbiddenScopes(IEnumerable<string> scopes)
    {
        return scopes
            .Where(s => ForbiddenScopes.Any(f =>
                string.Equals(s, f, StringComparison.OrdinalIgnoreCase)))
            .ToList();
    }

    /// <summary>
    /// Check if a raw token string contains any forbidden scopes.
    /// </summary>
    /// <param name="token">Raw access token string.</param>
    /// <returns>A <see cref="ScopeCheckResult"/> indicating whether the token is valid.</returns>
    public static ScopeCheckResult CheckScopes(string token)
    {
        var payload = DecodeJwtPayload(token);
        if (payload == null)
        {
            // Opaque token — we can't check scopes from the token itself.
            // The caller should use ValidateTokenScopes() with the MSAL result instead.
            return new ScopeCheckResult { Valid = true, Opaque = true };
        }

        // The `scp` claim is a space-separated string of granted scopes
        var scp = "";
        if (payload.Value.TryGetProperty("scp", out var scpElement))
        {
            scp = scpElement.GetString() ?? "";
        }

        var scopes = string.IsNullOrEmpty(scp)
            ? new List<string>()
            : scp.Split(' ', StringSplitOptions.RemoveEmptyEntries).ToList();

        var forbidden = FindForbiddenScopes(scopes);

        return new ScopeCheckResult
        {
            Valid = forbidden.Count == 0,
            Forbidden = forbidden.Count > 0 ? forbidden : null,
            Scopes = scopes
        };
    }

    /// <summary>
    /// Validate token scopes from an MSAL AuthenticationResult and throw if any
    /// forbidden scopes are present.
    ///
    /// Called by GraphClient.GetTokenAsync() on every token acquisition as defense-in-depth.
    /// Checks both the MSAL scopes array AND the JWT claims (if decodable).
    /// For opaque tokens (personal accounts), the scopes array is the only source of truth.
    /// </summary>
    /// <param name="result">MSAL AuthenticationResult containing scopes and access token.</param>
    /// <exception cref="InvalidOperationException">If any forbidden scope is detected.</exception>
    public static ScopeCheckResult ValidateTokenScopes(AuthenticationResult result)
    {
        // Check the MSAL result's scopes array
        var forbidden = FindForbiddenScopes(result.Scopes);
        if (forbidden.Count > 0)
        {
            throw new InvalidOperationException(
                $"SECURITY: Token contains forbidden scope(s): {string.Join(", ", forbidden)}. " +
                "This application must not have Mail.Send permission. " +
                "Please re-register the Azure app without Mail.Send.");
        }

        // Belt-and-suspenders: also decode and check the JWT if possible
        if (!string.IsNullOrEmpty(result.AccessToken))
        {
            var jwtResult = CheckScopes(result.AccessToken);
            if (!jwtResult.Valid)
            {
                throw new InvalidOperationException(
                    $"SECURITY: Token contains forbidden scope(s): {string.Join(", ", jwtResult.Forbidden!)}. " +
                    "This application must not have Mail.Send permission. " +
                    "Please re-register the Azure app without Mail.Send.");
            }
        }

        return new ScopeCheckResult { Valid = true, Scopes = result.Scopes.ToList() };
    }

    /// <summary>
    /// Validate a raw token string and throw if any forbidden scopes are present.
    /// Used for backward compatibility / direct token validation without an MSAL result.
    /// </summary>
    /// <param name="token">Raw access token string.</param>
    /// <exception cref="InvalidOperationException">If any forbidden scope is detected.</exception>
    public static ScopeCheckResult ValidateTokenScopes(string token)
    {
        var result = CheckScopes(token);
        if (!result.Valid)
        {
            throw new InvalidOperationException(
                $"SECURITY: Token contains forbidden scope(s): {string.Join(", ", result.Forbidden!)}. " +
                "This application must not have Mail.Send permission. " +
                "Please re-register the Azure app without Mail.Send.");
        }
        return result;
    }
}
