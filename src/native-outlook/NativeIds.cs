using System.Text.Json;
using Microsoft.M365Tool.Native.Contracts;

namespace Microsoft.M365Tool.Native.Outlook;

internal static class NativeIds
{
    public static bool TryWellKnownFolder(string? value, out string name)
    {
        name = (value ?? "inbox").ToLowerInvariant() switch
        {
            "inbox" => "inbox",
            "sent" or "sent items" or "sentitems" => "sentitems",
            "drafts" => "drafts",
            "deleted items" or "deleteditems" => "deleteditems",
            "archive" => "archive",
            "junk" or "junkemail" => "junkemail",
            _ => ""
        };
        return name.Length > 0;
    }

    public static string Encode(string value, NativeAccountBinding account, string kind)
    {
        if (string.IsNullOrEmpty(value))
            throw new NativeException("NATIVE_PROTOCOL", "Exchange omitted a required source ID. Retry the read or use a supported account.");
        var bytes = JsonSerializer.SerializeToUtf8Bytes(
            new NativeSourceId(account.TenantId, account.ObjectId, kind, value),
            NativeJsonContext.Default.NativeSourceId);
        return "native-v1." + Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
    }

    public static string Decode(string? value, NativeAccountBinding account, string kind)
    {
        try
        {
            if (value is null || value.Length > 16384 || !value.StartsWith("native-v1.", StringComparison.Ordinal))
                throw new FormatException();
            var encoded = value[10..].Replace('-', '+').Replace('_', '/');
            encoded = encoded.PadRight((encoded.Length + 3) / 4 * 4, '=');
            var reference = JsonSerializer.Deserialize(Convert.FromBase64String(encoded), NativeJsonContext.Default.NativeSourceId);
            if (reference is null || reference.Kind != kind || string.IsNullOrEmpty(reference.Value) ||
                !string.Equals(reference.TenantId, account.TenantId, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(reference.ObjectId, account.ObjectId, StringComparison.OrdinalIgnoreCase))
                throw new FormatException();
            return reference.Value;
        }
        catch (Exception ex) when (ex is FormatException or JsonException)
        {
            throw new NativeException("NATIVE_SOURCE_ID", "Use a native source ID returned for this account and item type. List the folder/messages again; Graph and other-account IDs cannot be reused.");
        }
    }
}
