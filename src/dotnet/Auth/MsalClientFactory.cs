/// <summary>
/// MSAL (Microsoft Authentication Library) client factory and token management.
///
/// Architecture overview:
///   1. Each CLI account gets its own MSAL PublicClientApplication (PCA)
///   2. The PCA handles token lifecycle: acquire, refresh, cache
///   3. Tokens are persisted via an encrypted cache plugin (TokenCacheHelper)
///   4. Silent acquisition is tried first; interactive/device-code flows are fallbacks
///
/// Why PublicClientApplication (not ConfidentialClient)?
///   - CLI apps are "public clients" — they run on the user's machine and can't keep
///     a client secret safe. MSAL enforces PKCE for public clients automatically.
///   - No client secret means the App Registration is safe to share across users.
///
/// Scope design decisions:
///   - Mail.Send is requested for direct sending from own account
///   - Mail.Send.Shared is also requested for delegate send-on-behalf-of
///   - offline_access gives us refresh tokens for long-lived sessions
///   - *.Shared scopes enable delegate access (--as flag)
///
/// SAFETY: The send command still prompts for confirmation before sending.
/// The permissions system can restrict Mail.Send per-account.
/// </summary>

using Microsoft.Identity.Client;

namespace OutlookCli.Auth;

public static class MsalClientFactory
{
    /// <summary>
    /// Scopes requested during authentication.
    ///
    /// Scopes are requested at login time and cannot be changed without re-authenticating.
    /// If you add scopes here, users must <c>auth logout</c> then <c>auth login</c> again.
    /// </summary>
    public static readonly string[] Scopes =
    {
        "User.Read",              // Read user profile (needed for auth status display)
        "Mail.Read",              // Read own mail
        "Mail.ReadWrite",         // Create drafts, move, flag, mark-read in own mailbox
        "Mail.Send",              // Send mail from own account
        "Mail.Read.Shared",       // Read delegate mailboxes (--as flag)
        "Mail.ReadWrite.Shared",  // Create drafts in delegate mailboxes
        "Mail.Send.Shared",       // Send on behalf of delegate
        "Calendars.Read",         // Read own calendar
        "Calendars.ReadWrite",    // Create events in own calendar
        "Calendars.Read.Shared",  // Read delegate calendars
        "offline_access",         // Gives us a refresh token for long-lived sessions
    };

    /// <summary>
    /// OneDrive scopes — opt-in only.
    /// Must be added to Azure App Registration API permissions before use.
    /// Including them in defaults breaks users whose App Registration lacks Files permissions.
    /// </summary>
    public static readonly string[] DriveScopes = { "Files.Read", "Files.ReadWrite" };

    /// <summary>
    /// Redirect port for interactive (PKCE) auth flow.
    /// Chosen to avoid conflicts with common dev servers (3000, 8080, etc.).
    /// </summary>
    public const int RedirectPort = 53847;

    /// <summary>
    /// Redirect URI for interactive auth, using the standard port.
    /// </summary>
    public static readonly string RedirectUri = $"http://localhost:{RedirectPort}/callback";

    /// <summary>
    /// Create an MSAL PublicClientApplication for a specific account.
    /// </summary>
    /// <param name="alias">Account nickname (e.g., "personal", "work").</param>
    /// <param name="clientId">Azure App Registration Application (client) ID.</param>
    /// <param name="tenantId">Azure tenant ID. Defaults to "common" which supports
    /// both personal and organizational accounts. Auto-corrected to "consumers" or
    /// "organizations" by AuthFlows if needed.</param>
    /// <returns>A configured <see cref="IPublicClientApplication"/>.</returns>
    public static IPublicClientApplication CreateMsalClient(string alias, string clientId, string tenantId = "common")
    {
        // Each account gets its own encrypted cache file (~/.outlook-cli/cache-{alias}.enc)
        var app = PublicClientApplicationBuilder
            .Create(clientId)
            // Authority determines which account types can authenticate.
            // /common = personal + work/school, /consumers = personal only,
            // /organizations = work/school only, /{tenant-id} = specific tenant
            .WithAuthority($"https://login.microsoftonline.com/{tenantId}")
            .WithRedirectUri(RedirectUri)
            .WithLogging((level, message, containsPii) =>
            {
                // Only log warnings and errors by default
                if (level <= Microsoft.Identity.Client.LogLevel.Warning)
                    System.Diagnostics.Debug.WriteLine($"[MSAL {level}] {message}");
            }, Microsoft.Identity.Client.LogLevel.Warning)
            .Build();

        // MSAL calls BeforeAccessAsync (decrypt from disk) and AfterAccessAsync
        // (encrypt to disk) around every token operation
        TokenCacheHelper.EnableSerialization(app, alias);

        return app;
    }

    /// <summary>
    /// Read-only scopes preset — only read permissions, no write/send capabilities.
    /// Used when an account is configured with mode: "read-only".
    /// </summary>
    public static readonly string[] ReadOnlyScopes =
    {
        "User.Read",
        "Mail.Read",
        "Mail.Read.Shared",
        "Calendars.Read",
        "Calendars.Read.Shared",
        "Contacts.Read",
        "offline_access",
    };

    /// <summary>
    /// Get the scopes for a specific account, respecting per-account configuration.
    /// Priority: custom scopes > read-only preset > global defaults.
    /// </summary>
    public static string[] GetScopesForAccount(Accounts.AccountConfig? account)
    {
        if (account?.Scopes is { Count: > 0 })
            return account.Scopes.ToArray();
        if (account?.IsReadOnly == true)
            return ReadOnlyScopes;
        return Scopes;
    }

    /// <summary>
    /// Attempt silent token acquisition using the cached refresh token.
    ///
    /// This is the primary token acquisition path — called before every Graph API request.
    /// MSAL handles refresh token rotation automatically:
    ///   1. If access token is still valid → returns it immediately (cached in memory)
    ///   2. If access token expired but refresh token is valid → exchanges for new tokens
    ///   3. If both expired → returns null (caller must initiate interactive login)
    ///
    /// Returns null if no cached account exists or if reauth is needed.
    /// Throws network errors so callers can distinguish "network down" from "token expired".
    /// </summary>
    public static async Task<AuthenticationResult?> AcquireTokenSilently(
        IPublicClientApplication app, Accounts.AccountConfig? accountConfig = null)
    {
        var accounts = await app.GetAccountsAsync();
        var account = accounts.FirstOrDefault();

        if (account == null)
            return null;

        try
        {
            var scopes = GetScopesForAccount(accountConfig);
            return await app.AcquireTokenSilent(scopes, account).ExecuteAsync();
        }
        catch (MsalUiRequiredException ex)
        {
            // Silent acquisition failed. Common causes:
            //   1. New scopes added in a code update (cached token has fewer scopes)
            //   2. Refresh token revoked or expired
            //   3. Password changed or MFA policy changed
            // In all cases, user must re-login to get a token with current scopes.
            Console.Error.WriteLine($"? Re-authentication required.");
            if (ex.Classification == UiRequiredExceptionClassification.ConsentRequired
                || ex.ErrorCode == "consent_required")
            {
                Console.Error.WriteLine("   Cause: New permissions needed (likely after a CLI update).");
            }
            Console.Error.WriteLine($"   Fix: Run `outlook-cli auth login --account <alias>` to authenticate.");
            return null;
        }
        catch (MsalServiceException ex) when (ex.ErrorCode == "invalid_grant")
        {
            // Refresh token is no longer valid — user must re-login.
            return null;
        }
        catch (MsalServiceException ex) when (
            ex.InnerException is HttpRequestException ||
            ex.InnerException is TaskCanceledException ||
            ex.StatusCode == 0)
        {
            // Network error during token refresh — rethrow so callers can show
            // "network error" instead of misleading "token expired" message.
            throw;
        }
        catch (MsalServiceException)
        {
            // Other MSAL service errors (e.g., server-side issues) — reauth needed.
            return null;
        }
    }
}
