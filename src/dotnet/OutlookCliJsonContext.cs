/// <summary>
/// JSON source generator context for NativeAOT compatibility.
///
/// Replaces reflection-based System.Text.Json serialization with compile-time
/// generated serializers. Every type that goes through JsonSerializer must be
/// registered here via [JsonSerializable(typeof(T))].
///
/// Usage: JsonSerializer.Serialize(obj, OutlookCliJsonContext.Default.TypeName)
///        JsonSerializer.Deserialize(json, OutlookCliJsonContext.Default.TypeName)
/// </summary>

using System.Text.Json;
using System.Text.Json.Serialization;
using OutlookCli.Accounts;
using OutlookCli.Database;
using OutlookCli.Security;
using OutlookCli.Watch;

namespace OutlookCli;

// Account management types (accounts.json)
[JsonSerializable(typeof(AccountConfig))]
[JsonSerializable(typeof(AccountsData))]
[JsonSerializable(typeof(Dictionary<string, AccountConfig>))]

// Alias management (aliases.json)
[JsonSerializable(typeof(Dictionary<string, string>))]

// Token validation
[JsonSerializable(typeof(ScopeCheckResult))]

// Graph API responses — parsed as JsonElement
[JsonSerializable(typeof(JsonElement))]
[JsonSerializable(typeof(JsonElement?))]

// Generic output types used by ToJsonElement and CLI responses
[JsonSerializable(typeof(Dictionary<string, JsonElement>))]
[JsonSerializable(typeof(List<JsonElement>))]
[JsonSerializable(typeof(string[]))]
[JsonSerializable(typeof(bool))]
[JsonSerializable(typeof(string))]
[JsonSerializable(typeof(int))]
[JsonSerializable(typeof(List<string>))]

// Watch configuration types
[JsonSerializable(typeof(WatchConfigData))]
[JsonSerializable(typeof(WatchEntry))]
[JsonSerializable(typeof(WatchRule))]
[JsonSerializable(typeof(WatchAction))]

// Database / operations log types
[JsonSerializable(typeof(OperationsStats))]
[JsonSerializable(typeof(OperationRecord))]
[JsonSerializable(typeof(List<OperationRecord>))]
[JsonSerializable(typeof(OperationsSummary))]
[JsonSerializable(typeof(DayCount))]
[JsonSerializable(typeof(CommandCount))]
[JsonSerializable(typeof(AccountStats))]
[JsonSerializable(typeof(List<DayCount>))]
[JsonSerializable(typeof(List<CommandCount>))]
[JsonSerializable(typeof(List<AccountStats>))]

// Anonymous-type replacements (used in Program.cs output)
[JsonSerializable(typeof(SuccessResponse))]
[JsonSerializable(typeof(AccountListResponse))]
[JsonSerializable(typeof(AuthStatusResponse))]
[JsonSerializable(typeof(AliasListResponse))]
[JsonSerializable(typeof(ErrorResponse))]

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    WriteIndented = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
)]
internal partial class OutlookCliJsonContext : JsonSerializerContext
{
}

// ── Response DTOs replacing anonymous types ─────────────

/// <summary>Generic success response for write operations.</summary>
internal record SuccessResponse(
    bool Success,
    string? MessageId = null,
    string? EventId = null,
    string? DraftId = null,
    bool? Flagged = null,
    bool? IsRead = null,
    string? Folder = null,
    string? Account = null,
    string? Email = null
);

/// <summary>Account list response.</summary>
internal record AccountListResponse(
    Dictionary<string, AccountConfig> Accounts,
    string? DefaultAccount
);

/// <summary>Auth status response.</summary>
internal record AuthStatusResponse(
    bool Authenticated,
    string? Account = null,
    string? Email = null,
    string? ExpiresOn = null,
    string[]? Scopes = null,
    string? Error = null
);

/// <summary>Alias list response.</summary>
internal record AliasListResponse(
    Dictionary<string, string> Aliases,
    int Count
);

/// <summary>Error response.</summary>
internal record ErrorResponse(
    bool Success,
    string Error
);
