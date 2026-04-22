/// <summary>
/// Multi-account registry — manages Azure AD app registrations and account metadata.
///
/// CONFIG DIRECTORY STRUCTURE (~/.outlook-cli/):
///   accounts.json   — account registry (this module)
///   aliases.json    — contact aliases (see AliasManager)
///   config.json     — global config overrides
///   cache-*.enc     — per-account MSAL token caches (managed by TokenCacheHelper)
///
/// ACCOUNTS.JSON FORMAT:
///   {
///     "defaultAccount": "work",
///     "accounts": {
///       "work": {
///         "alias": "work",
///         "email": "user@company.com",
///         "tenantId": "common",
///         "clientId": "xxxxxxxx-...",
///         "homeAccountId": "..."
///       }
///     }
///   }
///
/// SINGLETON PATTERN: AccountManager uses a Lazy&lt;T&gt; singleton because multiple CLI
/// commands in the same process need a consistent view of account state, and re-reading
/// the file for every operation is wasteful.
///
/// FILE FORMAT INTEROP: The accounts.json format is identical to the Node.js implementation,
/// so switching between implementations is seamless.
/// </summary>

using System.Text.Json;
using System.Text.Json.Serialization;

using Microsoft.M365Tool.Common;

namespace Microsoft.M365Tool.Cli.Accounts;

/// <summary>
/// Represents a single account configuration entry in accounts.json.
/// </summary>
public class AccountConfig
{
    [JsonPropertyName("alias")]
    public string Alias { get; set; } = "";

    [JsonPropertyName("email")]
    public string? Email { get; set; }

    [JsonPropertyName("tenantId")]
    public string TenantId { get; set; } = "common";

    [JsonPropertyName("clientId")]
    public string ClientId { get; set; } = "";

    [JsonPropertyName("homeAccountId")]
    public string? HomeAccountId { get; set; }

    /// <summary>
    /// Account permission mode: "full" (default) or "read-only".
    /// Read-only accounts cannot perform write operations (send, draft, move, delete, etc.).
    /// </summary>
    [JsonPropertyName("mode")]
    public string Mode { get; set; } = "full";

    /// <summary>
    /// Custom MSAL scopes for this account. When set, overrides the default global scopes.
    /// Used for per-account permission tiers (e.g., read-only accounts request only read scopes).
    /// </summary>
    [JsonPropertyName("scopes")]
    public List<string>? Scopes { get; set; }

    /// <summary>
    /// Backend provider for this account: "graph" (default) or "bridge".
    ///
    /// WHY A PROVIDER FIELD:
    ///   Enterprise environments often can't use Graph API (requires Azure AD app registration
    ///   + admin consent). The "bridge" provider routes operations through a COM Bridge server
    ///   running on a machine with Outlook Desktop, bypassing Graph API entirely.
    ///   Default is "graph" for backward compatibility — existing accounts work unchanged.
    /// </summary>
    [JsonPropertyName("provider")]
    public string? Provider { get; set; }

    /// <summary>
    /// URL of the COM Bridge server. Only used when provider is "bridge".
    /// Example: "http://machine-a:8465" or "http://localhost:8465" (via SSH tunnel).
    /// </summary>
    [JsonPropertyName("bridgeUrl")]
    public string? BridgeUrl { get; set; }

    /// <summary>
    /// Shared secret for authenticating with the COM Bridge server.
    /// Used for HMAC request signing and AES-256-GCM payload encryption.
    /// Only used when provider is "bridge".
    /// </summary>
    [JsonPropertyName("bridgeSecret")]
    public string? BridgeSecret { get; set; }

    /// <summary>
    /// Account name for multi-store routing on the bridge.
    /// Maps to the `accounts` map in bridge.json. When set, the CLI passes
    /// ?account={bridgeAccount} on all bridge requests, routing them to a
    /// specific Outlook store.
    /// </summary>
    [JsonPropertyName("bridgeAccount")]
    public string? BridgeAccount { get; set; }

    /// <summary>Returns true if this account is configured as read-only.</summary>
    [JsonIgnore]
    public bool IsReadOnly => string.Equals(Mode, "read-only", StringComparison.OrdinalIgnoreCase);
}

/// <summary>
/// Root structure of accounts.json — matches the Node.js format exactly.
/// </summary>
internal class AccountsData
{
    [JsonPropertyName("defaultAccount")]
    public string? DefaultAccount { get; set; }

    [JsonPropertyName("accounts")]
    public Dictionary<string, AccountConfig> Accounts { get; set; } = new();
}

public class AccountManager
{
    private static readonly Lazy<AccountManager> _instance = new(() => new AccountManager());

    /// <summary>Singleton instance — lazy-initializes on first access so the file is only read when needed.</summary>
    public static AccountManager Instance => _instance.Value;

    private static readonly string _configDir = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".outlook-cli");
    private static readonly string _accountsFile = Path.Combine(_configDir, "accounts.json");

    private AccountsData _data;

    /// <summary>Path to the configuration directory (~/.outlook-cli/).</summary>
    public string ConfigDir => _configDir;

    private AccountManager()
    {
        _data = LoadAccounts();
    }

    private static void EnsureConfigDir()
    {
        if (!Directory.Exists(_configDir))
            Directory.CreateDirectory(_configDir);
    }

    /// <summary>
    /// Load accounts.json from disk. Returns a blank registry on missing or corrupted file.
    /// </summary>
    private static AccountsData LoadAccounts()
    {
        EnsureConfigDir();
        if (!File.Exists(_accountsFile))
            return new AccountsData();

        try
        {
            // WHY AtomicFileHelper.ReadAllTextSafe instead of File.ReadAllText:
            //   File.ReadAllText opens with FileShare.Read only, which blocks concurrent
            //   atomic writers (File.Replace needs delete access). During integration tests,
            //   back-to-back CLI processes may overlap on this file. ReadAllTextSafe uses
            //   FileShare.ReadWrite|Delete to avoid blocking. See AtomicFileHelper.cs for details.
            var json = AtomicFileHelper.ReadAllTextSafe(_accountsFile);
            return JsonSerializer.Deserialize(json, OutlookCliJsonContext.Default.AccountsData) ?? new AccountsData();
        }
        catch
        {
            // WHY swallow all exceptions: If accounts.json is corrupted (partial write,
            // manual edit error), starting fresh is better than crashing. The user can
            // re-add accounts with `outlook-cli account add`.
            return new AccountsData();
        }
    }

    public void Save()
    {
        EnsureConfigDir();
        var json = JsonSerializer.Serialize(_data, OutlookCliJsonContext.Default.AccountsData);

        // WHY AtomicFileHelper.WriteAllTextAtomic instead of File.WriteAllText:
        //   accounts.json is read by every CLI invocation (to resolve --account).
        //   File.WriteAllText holds an exclusive lock during the write, which blocks
        //   concurrent readers. WriteAllTextAtomic writes to a temp file first, then
        //   atomically replaces, so readers always see a complete file. This prevents
        //   "file in use" errors during integration tests with overlapping processes.
        AtomicFileHelper.WriteAllTextAtomic(_accountsFile, json);
    }

    /// <summary>Re-read accounts.json from disk (useful if edited externally).</summary>
    public void Reload()
    {
        _data = LoadAccounts();
    }

    /// <summary>Get account config by alias, or null if not found.</summary>
    public AccountConfig? GetAccount(string alias)
    {
        return _data.Accounts.TryGetValue(alias, out var account) ? account : null;
    }

    /// <summary>
    /// Add or update an account. Merges new info with existing data so partial
    /// updates (e.g., just changing tenantId) don't wipe other fields.
    /// Auto-promotes the first account added to be the default.
    /// </summary>
    public void AddAccount(string alias, string clientId, string tenantId = "common",
        string? email = null, string? homeAccountId = null, string? mode = null, List<string>? scopes = null,
        string? provider = null, string? bridgeUrl = null, string? bridgeSecret = null,
        string? bridgeAccount = null)
    {
        if (_data.Accounts.TryGetValue(alias, out var existing))
        {
            existing.ClientId = clientId;
            existing.TenantId = tenantId;
            if (email != null) existing.Email = email;
            if (homeAccountId != null) existing.HomeAccountId = homeAccountId;
            if (mode != null) existing.Mode = mode;
            if (scopes != null) existing.Scopes = scopes;

            // WHY null-check before overwriting: auth login calls AddAccount() without bridge
            // fields. Without null guards, re-authenticating would clear the bridge config,
            // forcing users to re-run account add with bridge flags after every login.
            if (provider != null) existing.Provider = provider;
            if (bridgeUrl != null) existing.BridgeUrl = bridgeUrl;
            if (bridgeSecret != null) existing.BridgeSecret = bridgeSecret;
            if (bridgeAccount != null) existing.BridgeAccount = bridgeAccount;
        }
        else
        {
            _data.Accounts[alias] = new AccountConfig
            {
                Alias = alias,
                ClientId = clientId,
                TenantId = tenantId,
                Email = email,
                HomeAccountId = homeAccountId,
                Mode = mode ?? "full",
                Scopes = scopes,
                Provider = provider,
                BridgeUrl = bridgeUrl,
                BridgeSecret = bridgeSecret,
                BridgeAccount = bridgeAccount
            };
        }

        // Set default if this is the first account
        if (string.IsNullOrEmpty(_data.DefaultAccount))
            _data.DefaultAccount = alias;

        Save();
    }

    /// <summary>
    /// Remove an account. If the removed account was the default, the first
    /// remaining account becomes the new default (arbitrary but predictable).
    /// </summary>
    public void RemoveAccount(string alias)
    {
        _data.Accounts.Remove(alias);

        if (_data.DefaultAccount == alias)
        {
            _data.DefaultAccount = _data.Accounts.Keys.FirstOrDefault();
        }

        Save();
    }

    /// <summary>
    /// Rename an account alias. Moves all config data to the new key.
    /// Updates the default alias if the renamed account was the default.
    /// </summary>
    public void RenameAccount(string oldAlias, string newAlias)
    {
        if (!_data.Accounts.TryGetValue(oldAlias, out var account))
            throw new KeyNotFoundException($"Account \"{oldAlias}\" not found.");

        if (_data.Accounts.ContainsKey(newAlias))
            throw new InvalidOperationException($"Account \"{newAlias}\" already exists.");

        // Move config to new key
        account.Alias = newAlias;
        _data.Accounts[newAlias] = account;
        _data.Accounts.Remove(oldAlias);

        // Update default if the renamed account was the default
        if (_data.DefaultAccount == oldAlias)
            _data.DefaultAccount = newAlias;

        Save();
    }

    /// <summary>
    /// Update just the email field of an existing account.
    ///
    /// WHY a dedicated method: bridge accounts discover their email from the
    /// bridge health endpoint. We cache it in accounts.json so it displays
    /// correctly even when the bridge is offline.
    /// </summary>
    public void UpdateAccountEmail(string alias, string email)
    {
        if (_data.Accounts.TryGetValue(alias, out var account))
        {
            account.Email = email;
            Save();
        }
    }

    /// <summary>List all configured accounts.</summary>
    public List<AccountConfig> ListAccounts()
    {
        return _data.Accounts.Values.ToList();
    }

    /// <summary>Get the alias of the default account, or null if none configured.</summary>
    public string? GetDefaultAlias()
    {
        return _data.DefaultAccount;
    }

    /// <summary>
    /// Set the default account.
    /// </summary>
    /// <exception cref="KeyNotFoundException">Thrown when the alias is not found.</exception>
    public void SetDefault(string alias)
    {
        if (!_data.Accounts.ContainsKey(alias))
            throw new KeyNotFoundException($"Account \"{alias}\" not found");

        _data.DefaultAccount = alias;
        Save();
    }

    /// <summary>
    /// Resolve an account alias to its config.
    ///
    /// Resolution order:
    ///   1. Explicit alias override (from --account flag)
    ///   2. Default account (first added, or explicitly set via set-default)
    ///   3. Error if no accounts configured
    ///
    /// Used by all CLI commands to determine which account's tokens to use.
    /// </summary>
    /// <returns>Tuple of (account config, resolved alias).</returns>
    public static (AccountConfig Account, string Alias) ResolveAccount(string? aliasOverride)
    {
        var manager = Instance;
        var alias = aliasOverride ?? manager.GetDefaultAlias();

        if (string.IsNullOrEmpty(alias))
        {
            Console.Error.WriteLine("No account configured. Run `outlook-cli account add <alias> --client-id <id>` first.");
            Environment.Exit(1);
        }

        var account = manager.GetAccount(alias!);
        if (account == null)
        {
            Console.Error.WriteLine($"Account \"{alias}\" not found. Run `outlook-cli account list` to see available accounts.");
            Environment.Exit(1);
        }

        return (account!, alias!);
    }
}
