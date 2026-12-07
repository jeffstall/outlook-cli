using System.Text.Json;
using Microsoft.M365Tool.Native.Contracts;

namespace Microsoft.M365Tool.Native.Outlook;

internal sealed class NativeException(string code, string message) : Exception(message)
{
    public string Code { get; } = code;
}

internal static class NativePolicy
{
    internal const string ClientId = "5d661950-3475-41cd-a2c3-d671a3162bc1";
    internal const string Resource = "https://outlook.office365.com";

    public static void ValidateRequest(NativeRequest request)
    {
        if (request.Protocol != NativeProtocol.Version)
            throw new NativeException("NATIVE_VERSION", "Install matching CLI and native module versions.");
        if (request.Operation is not ("bind" or "status" or "listFolders" or "listMessages" or "getMessage" or "getConversation" or "listAttachments" or "listCalendarEvents"))
            throw new NativeException("NATIVE_UNSUPPORTED", "This native module only supports account binding, mail reads and bounded own-calendar reads. Use a configured Graph/COM account for other operations.");
        if (request.Operation == "bind")
        {
            if (request.Account is not null ||
                request.UseBrokerDefault == !string.IsNullOrWhiteSpace(request.AccountSelector))
                throw new NativeException("NATIVE_SELECTION", "Choose exactly one of --native-account or --use-broker-default when registering a new alias.");
        }
        else
        {
            ValidateBinding(request.Account);
            if (request.AccountSelector is not null || request.UseBrokerDefault)
                throw new NativeException("NATIVE_SELECTION", "Reads require the saved account binding, not a new account selector.");
        }
        if (request.Top is < 1 or > 100 || request.Skip < 0 || request.Skip > int.MaxValue - 100)
            throw new NativeException("NATIVE_PAGE_LIMIT", "Use --top between 1 and 100 and a nonnegative --skip below 2147483548.");
        if (request.Operation is "getMessage" or "getConversation" or "listAttachments")
            NativeIds.Decode(request.ItemId, request.Account!, "item");
        if (request.Operation == "listMessages" && !NativeIds.TryWellKnownFolder(request.Folder, out _))
            NativeIds.Decode(request.Folder, request.Account!, "folder");
        if (request.Operation == "listCalendarEvents")
            NativeCalendar.ValidateRequest(request);
        else if (request.Operation == "getConversation")
        {
            if (request.MaxItems is < 1 or > 100 || request.StartDateTime is not null ||
                request.EndDateTime is not null || request.Folder is not null || request.Skip != 0 || request.UnreadOnly)
                throw new NativeException("NATIVE_CONVERSATION_SCOPE", "Use a saved message ID and maxItems 1-100 for one primary-mailbox conversation.");
        }
        else if (request.StartDateTime is not null || request.EndDateTime is not null || request.MaxItems is not null)
            throw new NativeException("NATIVE_CALENDAR_WINDOW", "Calendar bounds are only valid with listCalendarEvents.");
    }

    public static void ValidateBinding(NativeAccountBinding? account)
    {
        if (account is null || !Guid.TryParse(account.TenantId, out _) ||
            !Guid.TryParse(account.ObjectId, out _) || string.IsNullOrWhiteSpace(account.AccountId) ||
            string.IsNullOrWhiteSpace(account.UserName))
            throw new NativeException("NATIVE_ACCOUNT", "Register a fully bound account using account add-native.");
    }

    // WAM is the token source. These are consistency checks, not a JWT signature-validation service.
    public static NativeClaims ReadClaims(string token, NativeAccountBinding? expected = null)
    {
        var parts = token.Split('.');
        if (parts.Length != 3)
            throw new NativeException("NATIVE_TOKEN", "The native provider requires an organizational WAM token. Check Windows work-account sign-in.");
        var encoded = parts[1].Replace('-', '+').Replace('_', '/');
        encoded = encoded.PadRight((encoded.Length + 3) / 4 * 4, '=');
        using var document = JsonDocument.Parse(Convert.FromBase64String(encoded));
        string Text(string name) => document.RootElement.TryGetProperty(name, out var value) ? value.ToString() : "";
        var tenant = Text("tid");
        var user = Text("oid");
        var audience = Text("aud").TrimEnd('/');
        var issuer = Text("iss").TrimEnd('/');
        var client = Text("appid");
        if (client.Length == 0) client = Text("azp");
        if (!Guid.TryParse(tenant, out _) || !Guid.TryParse(user, out _) ||
            audience is not (Resource or "https://outlook.office.com" or "00000002-0000-0ff1-ce00-000000000000") ||
            (!issuer.Equals($"https://sts.windows.net/{tenant}", StringComparison.OrdinalIgnoreCase) &&
             !issuer.Equals($"https://login.microsoftonline.com/{tenant}/v2.0", StringComparison.OrdinalIgnoreCase)) ||
            !client.Equals(ClientId, StringComparison.OrdinalIgnoreCase))
            throw new NativeException("NATIVE_TOKEN_CONTEXT", "Windows returned a different resource, client or directory context. Recheck the registered native account.");
        if (!long.TryParse(Text("exp"), out var expires) ||
            expires <= DateTimeOffset.UtcNow.AddSeconds(30).ToUnixTimeSeconds() ||
            (document.RootElement.TryGetProperty("nbf", out _) &&
             (!long.TryParse(Text("nbf"), out var notBefore) || notBefore > DateTimeOffset.UtcNow.AddMinutes(2).ToUnixTimeSeconds())))
            throw new NativeException("NATIVE_TOKEN_LIFETIME", "The broker token is expired or not yet valid. Check the system clock and Windows sign-in.");
        var scopes = Text("scp").Split(' ', StringSplitOptions.RemoveEmptyEntries);

        // Exchange delegated scopes are evaluated here only; the CLI's Graph validators are unchanged.
        if (Text("idtyp") == "app" ||
            !scopes.Any(s => s is "Mail.Read" or "Mail.ReadWrite" or "Mail.Read.All" or "Mail.ReadWrite.All"))
            throw new NativeException("NATIVE_TOKEN_SCOPE", "A delegated Exchange mail-reading context is required. Check Windows Outlook sign-in.");
        if (expected is not null &&
            (!tenant.Equals(expected.TenantId, StringComparison.OrdinalIgnoreCase) ||
             !user.Equals(expected.ObjectId, StringComparison.OrdinalIgnoreCase)))
            throw new NativeException("NATIVE_ACCOUNT_MISMATCH", "Windows selected a different account. No mailbox request was made; register a new alias for the intended account.");
        var name = new[] { Text("preferred_username"), Text("upn"), Text("unique_name") }
            .FirstOrDefault(n => !string.IsNullOrWhiteSpace(n)) ?? "";
        if (!name.Contains('@') || name.Contains('\r') || name.Contains('\n'))
            throw new NativeException("NATIVE_ROUTING", "Windows did not supply an Exchange routing identity. Check Outlook sign-in.");
        return new(tenant, user, name, expires);
    }
}

internal sealed record NativeClaims(string TenantId, string ObjectId, string UserName, long Expires);
