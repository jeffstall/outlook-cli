using System.Text.Json;
using System.Text.Json.Serialization;

namespace Microsoft.M365Tool.Native.Contracts;

public static class NativeProtocol
{
    public const int Version = 1;
    public const int MaxRequestBytes = 64 * 1024;
    public const int MaxResponseBytes = 16 * 1024 * 1024;
    public const int TimeoutSeconds = 120;
}

public sealed record NativeAccountBinding(
    string AccountId, string TenantId, string ObjectId, string UserName);

public sealed class NativeRequest
{
    public int Protocol { get; set; } = NativeProtocol.Version;
    public string Operation { get; set; } = "";
    public NativeAccountBinding? Account { get; set; }
    public string? AccountSelector { get; set; }
    public bool UseBrokerDefault { get; set; }
    public string? Folder { get; set; }
    public string? ItemId { get; set; }
    public int Top { get; set; } = 25;
    public int Skip { get; set; }
    public bool UnreadOnly { get; set; }
    public bool Plain { get; set; }
    public string? StartDateTime { get; set; }
    public string? EndDateTime { get; set; }
    public int? MaxItems { get; set; }
}

public sealed record NativeError(string Code, string Message);
public sealed record NativeResponse(int Protocol, bool Ok, JsonElement? Data, NativeError? Error);
public sealed record NativeSourceId(string TenantId, string ObjectId, string Kind, string Value);

[JsonSerializable(typeof(NativeRequest))]
[JsonSerializable(typeof(NativeResponse))]
[JsonSerializable(typeof(NativeAccountBinding))]
[JsonSerializable(typeof(NativeSourceId))]
[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow)]
public partial class NativeJsonContext : JsonSerializerContext;
