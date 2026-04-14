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
///   - Mail.Send is intentionally NEVER requested (hard security boundary)
///   - Mail.Send.Shared IS requested — it's a completely separate permission that only
///     allows sending on behalf of users who've explicitly granted delegate access
///   - offline_access gives us refresh tokens for long-lived sessions
///   - *.Shared scopes enable delegate access (--as flag)
/// </summary>

using Microsoft.Identity.Client;

namespace OutlookCli.Auth;

public static class MsalClientFactory
{
    /// <summary>
    /// Scopes requested during authentication.
    ///
    /// CRITICAL: Mail.Send must NEVER appear here. The TokenValidator module
    /// provides defense-in-depth by rejecting tokens that contain Mail.Send.
    ///
    /// Scopes are requested at login time and cannot be changed without re-authenticating.
    /// If you add scopes here, users must <c>auth logout</c> then <c>auth login</c> again.
    /// </summary>
    public static readonly string[] Scopes =
    {
        "User.Read",              // Read user profile (needed for auth status display)
        "Mail.Read",              // Read own mail
        "Mail.ReadWrite",         // Create drafts, move, flag, mark-read in own mailbox
        "Mail.Read.Shared",       // Read delegate mailboxes (--as flag)
        "Mail.ReadWrite.Shared",  // Create drafts in delegate mailboxes
        "Mail.Send.Shared",       // Send on behalf of delegate (NOT the same as Mail.Send)
        "Calendars.Read",         // Read own calendar
        "Calendars.ReadWrite",    // Create events in own calendar
        "Calendars.Read.Shared",  // Read delegate calendars
        "offline_access",         // Gives us a refresh token for long-lived sessions
    };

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
    /// Attempt silent token acquisition using the cached refresh token.
    ///
    /// This is the primary token acquisition path — called before every Graph API request.
    /// MSAL handles refresh token rotation automatically:
    ///   1. If access token is still valid → returns it immediately (cached in memory)
    ///   2. If access token expired but refresh token is valid → exchanges for new tokens
    ///   3. If both expired → returns null (caller must initiate interactive login)
    ///
    /// Returns null if no cached account exists or silent acquisition fails.
    /// </summary>
    public static async Task<AuthenticationResult?> AcquireTokenSilently(IPublicClientApplication app)
    {
        var accounts = await app.GetAccountsAsync();
        var account = accounts.FirstOrDefault();

        if (account == null)
            return null;

        try
        {
            // accounts[0] — we store one account per PCA instance (one per alias).
            // Multi-account is handled by having separate PCA instances, not multiple
            // accounts in a single PCA.
            return await app.AcquireTokenSilent(Scopes, account).ExecuteAsync();
        }
        catch (MsalUiRequiredException)
        {
            // Silent acquisition can fail if refresh token is revoked, expired,
            // or the user's password changed. Caller should prompt for re-login.
            return null;
        }
        catch (MsalServiceException)
        {
            return null;
        }
    }
}
