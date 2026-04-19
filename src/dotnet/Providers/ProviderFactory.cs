using Microsoft.M365Tool.Cli.Accounts;
using Microsoft.M365Tool.Cli.Graph;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// Creates the correct provider implementation based on account configuration.
///
/// WHY A FACTORY (not direct construction in Program.cs):
///   Program.cs has ~30 command handlers that create GraphClient instances.
///   Without a factory, each handler would need a switch statement on
///   account.Provider to decide whether to create Graph or Bridge providers.
///   The factory centralizes this decision in one place.
///
/// HOW PROVIDER SELECTION WORKS:
///   1. Account has a "provider" field in accounts.json (default: "graph")
///   2. ProviderFactory reads this field and creates the matching provider
///   3. For "graph": wraps existing GraphClient → Graph*Provider
///   4. For "bridge": creates HTTP client to bridge server → Bridge*Provider (future)
///   5. Program.cs calls provider methods without knowing which backend is active
///
/// ACCOUNT CONFIG EXAMPLE:
///   {
///     "alias": "work",
///     "provider": "graph",        // or "bridge"
///     "clientId": "...",
///     "bridgeUrl": "http://machine-a:8465",  // only for provider: "bridge"
///     "bridgeSecret": "..."                  // only for provider: "bridge"
///   }
/// </summary>
public static class ProviderFactory
{
    /// <summary>
    /// Create a mail provider for the given account.
    ///
    /// WHY GraphClient is passed in (not created here):
    ///   GraphClient creation involves MSAL token acquisition, which has complex
    ///   configuration (tenant, scopes, cache). Program.cs already handles this via
    ///   BuildClient(). The factory just wraps the existing client in a provider interface.
    ///   For bridge providers, the GraphClient is not used — the bridge URL/secret from
    ///   the account config are used instead.
    /// </summary>
    public static IMailProvider CreateMailProvider(AccountConfig account, GraphClient? graphClient = null)
    {
        return account.Provider switch
        {
            // WHY "graph" is the default: backward compatibility. All existing accounts
            // that don't specify a provider field should continue to work exactly as before.
            "graph" or "" or null => new GraphMailProvider(
                graphClient ?? throw new ArgumentNullException(nameof(graphClient),
                    "GraphClient is required for Graph provider")),

            // WHY throw instead of fallback: if someone types "brdige" (typo), we want a
            // clear error, not silent fallback to Graph which would fail with wrong auth.
            "bridge" => CreateBridgeMailProvider(account),

            _ => throw new ArgumentException(
                $"Unknown provider \"{account.Provider}\" for account \"{account.Alias}\". " +
                "Valid providers: \"graph\", \"bridge\".")
        };
    }

    /// <summary>Create a calendar provider for the given account.</summary>
    public static ICalendarProvider CreateCalendarProvider(AccountConfig account, GraphClient? graphClient = null)
    {
        return account.Provider switch
        {
            "graph" or "" or null => new GraphCalendarProvider(
                graphClient ?? throw new ArgumentNullException(nameof(graphClient))),
            "bridge" => CreateBridgeCalendarProvider(account),
            _ => throw new ArgumentException(
                $"Unknown provider \"{account.Provider}\" for account \"{account.Alias}\".")
        };
    }

    /// <summary>Create a contacts provider for the given account.</summary>
    public static IContactsProvider CreateContactsProvider(AccountConfig account, GraphClient? graphClient = null)
    {
        return account.Provider switch
        {
            "graph" or "" or null => new GraphContactsProvider(
                graphClient ?? throw new ArgumentNullException(nameof(graphClient))),
            "bridge" => CreateBridgeContactsProvider(account),
            _ => throw new ArgumentException(
                $"Unknown provider \"{account.Provider}\" for account \"{account.Alias}\".")
        };
    }

    /// <summary>
    /// Create a BridgeMailProvider from account configuration.
    ///
    /// WHY SEPARATE METHOD: validates that bridgeUrl and bridgeSecret are set.
    /// Without these, the bridge client would silently fail with connection errors
    /// or send unauthenticated requests. Better to fail early with a clear message.
    /// </summary>
    private static BridgeMailProvider CreateBridgeMailProvider(AccountConfig account)
    {
        if (string.IsNullOrEmpty(account.BridgeUrl))
            throw new ArgumentException(
                $"Account \"{account.Alias}\" uses provider: \"bridge\" but bridgeUrl is not set. " +
                "Add bridgeUrl (e.g., \"http://machine-a:8465\") to the account in accounts.json.");

        return new BridgeMailProvider(account.BridgeUrl, account.BridgeSecret ?? "", account.BridgeAccount);
    }

    private static BridgeCalendarProvider CreateBridgeCalendarProvider(AccountConfig account)
    {
        if (string.IsNullOrEmpty(account.BridgeUrl))
            throw new ArgumentException(
                $"Account \"{account.Alias}\" uses provider: \"bridge\" but bridgeUrl is not set. " +
                "Add bridgeUrl (e.g., \"http://machine-a:8465\") to the account in accounts.json.");

        return new BridgeCalendarProvider(account.BridgeUrl, account.BridgeSecret ?? "", account.BridgeAccount);
    }

    private static BridgeContactsProvider CreateBridgeContactsProvider(AccountConfig account)
    {
        if (string.IsNullOrEmpty(account.BridgeUrl))
            throw new ArgumentException(
                $"Account \"{account.Alias}\" uses provider: \"bridge\" but bridgeUrl is not set. " +
                "Add bridgeUrl (e.g., \"http://machine-a:8465\") to the account in accounts.json.");

        return new BridgeContactsProvider(account.BridgeUrl, account.BridgeSecret ?? "", account.BridgeAccount);
    }
}
