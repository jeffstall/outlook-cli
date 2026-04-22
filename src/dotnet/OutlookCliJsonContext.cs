/// <summary>
/// JSON source generator context for NativeAOT compatibility.
///
/// WHY THIS IS REQUIRED:
///   NativeAOT (ahead-of-time compilation) strips unused code, including reflection metadata.
///   System.Text.Json normally uses reflection to discover properties at runtime, but in a
///   NativeAOT binary, that metadata is gone. The [JsonSerializable] attributes tell the
///   compiler to generate serialization code AT COMPILE TIME for each listed type.
///
/// WHY EVERY TYPE MUST BE REGISTERED:
///   If a type is not listed here, JsonSerializer.Serialize/Deserialize will throw
///   "Serialization and deserialization of X are not supported" at runtime. This ONLY
///   manifests in the published NativeAOT binary — `dotnet run` uses reflection and works
///   fine, masking the bug. Always test with the published binary after adding types.
///
/// WHY RESPONSE DTOs INSTEAD OF ANONYMOUS TYPES:
///   C# anonymous types (new { Success = true, ... }) cannot be registered in JsonSerializerContext
///   because they have compiler-generated names that vary across builds. The record types below
///   (SuccessResponse, ErrorResponse, etc.) are named replacements that can be registered.
///
/// Usage: JsonSerializer.Serialize(obj, OutlookCliJsonContext.Default.TypeName)
///        JsonSerializer.Deserialize(json, OutlookCliJsonContext.Default.TypeName)
/// </summary>

using System.Text.Json;
using System.Text.Json.Serialization;
using Microsoft.M365Tool.Cli.Accounts;
using Microsoft.M365Tool.Cli.Database;
using Microsoft.M365Tool.Common.Security;
using Microsoft.M365Tool.Cli.Security;
using Microsoft.M365Tool.Cli.Watch;

namespace Microsoft.M365Tool.Cli;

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

// Last-results mapping (last-results.json with account tracking)
[JsonSerializable(typeof(Output.LastResultsData))]

// WHY CamelCase: Graph API uses camelCase JSON, and our CLI output must match Node.js output
// exactly (camelCase keys). Without this, C# PascalCase properties serialize as "Success" not "success".
// WHY WriteIndented: Human-readable JSON output for --json mode and config files.
// WHY WhenWritingNull: Keeps JSON output clean — omits optional fields (like DraftId on a send
// response) rather than including "draftId": null. Matches Node.js behavior which skips undefined keys.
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
