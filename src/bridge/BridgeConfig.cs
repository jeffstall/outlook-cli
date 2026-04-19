using System.Text.Json;
using System.Text.Json.Serialization;

namespace Microsoft.M365Tool.Bridge;

/// <summary>
/// Configuration for the COM Bridge server.
///
/// WHY JSON CONFIG (not command-line args):
///   The bridge has many settings (bind address, secrets, access mode, send controls,
///   redaction rules). Command-line args would be unwieldy. A JSON file is easy to
///   edit, version-control, and copy between machines.
///
/// WHY LOADED FROM ~/.outlook-cli/bridge.json:
///   Same config directory as the CLI. Keeps all outlook-cli config together.
///   The bridge and CLI may run on different machines, but using the same directory
///   structure keeps things predictable.
///
/// SECURITY MODEL:
///   - bridgeSecret: shared passphrase for HMAC auth + AES payload encryption
///   - mode: "read-only" blocks ALL write operations (send, move, delete, etc.)
///   - sendControls: per-recipient restrictions, max recipients, require subject
///   - redaction: PII redaction on response data before it leaves the bridge
///   All security is enforced on the bridge side — the CLI is untrusted.
/// </summary>
public class BridgeConfig
{
    /// <summary>Address to bind the HTTP server to. Default "localhost" for local-only access.</summary>
    [JsonPropertyName("bind")]
    public string Bind { get; set; } = "localhost";

    /// <summary>Port for the HTTP server. Default 8465 (M365 → 8+M365).</summary>
    [JsonPropertyName("port")]
    public int Port { get; set; } = 8465;

    /// <summary>
    /// Shared secret for HMAC request authentication and AES payload encryption.
    /// Both the CLI and bridge must use the same secret.
    /// WHY NOT a password hash: the secret is used for HMAC signing (not stored),
    /// so we need the raw value. The secret never leaves the machine — it's in config only.
    /// </summary>
    [JsonPropertyName("bridgeSecret")]
    public string BridgeSecret { get; set; } = "";

    /// <summary>
    /// Access mode: "full" (default) or "read-only".
    /// WHY ENFORCED ON THE BRIDGE: The CLI is untrusted — anyone with the secret can
    /// connect. Read-only mode on the bridge prevents write operations even if a
    /// compromised CLI tries to send mail or delete messages.
    /// </summary>
    [JsonPropertyName("mode")]
    public string Mode { get; set; } = "full";

    /// <summary>
    /// Whether to enable PII redaction on response data.
    /// WHY ON THE BRIDGE: Redaction must happen before data crosses the network.
    /// Even with encrypted transport, the CLI machine may be less trusted.
    /// </summary>
    [JsonPropertyName("redactPii")]
    public bool RedactPii { get; set; } = false;

    /// <summary>Controls for outbound email (only used when mode is "full").</summary>
    [JsonPropertyName("sendControls")]
    public SendControlsConfig? SendControls { get; set; }

    /// <summary>
    /// Named account mappings: alias → Outlook store identifier.
    ///
    /// WHY ACCOUNT MAP:
    ///   Outlook profiles can have multiple stores (accounts). The CLI sends
    ///   ?account=work which maps to a specific Outlook store via its StoreID.
    ///   Without this map, the bridge always uses the default store.
    ///
    /// Example bridge.json:
    ///   "accounts": {
    ///     "work": { "storeId": "0000000038..." },
    ///     "shared": { "storeId": "0000000047..." }
    ///   }
    ///
    /// Use GET /api/stores to discover available store IDs.
    /// </summary>
    [JsonPropertyName("accounts")]
    public Dictionary<string, BridgeAccountConfig>? Accounts { get; set; }

    /// <summary>Returns true if the bridge is in read-only mode.</summary>
    [JsonIgnore]
    public bool IsReadOnly => string.Equals(Mode, "read-only", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Load config from ~/.outlook-cli/bridge.json, or return defaults if not found.
    /// </summary>
    public static BridgeConfig Load()
    {
        var configDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".outlook-cli");
        var configFile = Path.Combine(configDir, "bridge.json");

        if (!File.Exists(configFile))
        {
            Console.Error.WriteLine($"No bridge config found at {configFile}");
            Console.Error.WriteLine("Using default configuration (localhost:8465, no auth).");
            Console.Error.WriteLine("Create bridge.json with a bridgeSecret for production use.");
            return new BridgeConfig();
        }

        var json = File.ReadAllText(configFile);
        return JsonSerializer.Deserialize<BridgeConfig>(json)
            ?? throw new InvalidOperationException($"Failed to parse {configFile}");
    }
}

/// <summary>
/// Controls for outbound email operations.
///
/// WHY THESE CONTROLS:
///   Even in "full" mode, you may want to restrict who the bridge can email.
///   This prevents accidental or malicious sends to external recipients.
///   Controls are enforced on the bridge before the COM send operation.
/// </summary>
public class SendControlsConfig
{
    /// <summary>Glob patterns for allowed recipients. Empty = allow all.</summary>
    [JsonPropertyName("allowedRecipients")]
    public List<string>? AllowedRecipients { get; set; }

    /// <summary>Glob patterns for blocked recipients. Checked after allowed.</summary>
    [JsonPropertyName("blockedRecipients")]
    public List<string>? BlockedRecipients { get; set; }

    /// <summary>Maximum recipients per email. 0 = unlimited.</summary>
    [JsonPropertyName("maxRecipients")]
    public int MaxRecipients { get; set; } = 0;

    /// <summary>Require a non-empty subject line.</summary>
    [JsonPropertyName("requireSubject")]
    public bool RequireSubject { get; set; } = false;
}

/// <summary>
/// Per-account configuration for multi-store routing.
///
/// WHY storeId (not display name):
///   Display names can change and aren't guaranteed unique. StoreID is a stable,
///   opaque identifier assigned by MAPI that uniquely identifies a store within
///   the Outlook profile. Use GET /api/stores to discover available StoreIDs.
/// </summary>
public class BridgeAccountConfig
{
    /// <summary>
    /// Outlook Store ID to route requests to. Obtained from GET /api/stores.
    /// </summary>
    [JsonPropertyName("storeId")]
    public string StoreId { get; set; } = "";
}
