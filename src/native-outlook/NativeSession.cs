using Windows.Security.Authentication.Web.Core;
using Windows.Security.Credentials;
using Microsoft.M365Tool.Native.Contracts;

namespace Microsoft.M365Tool.Native.Outlook;

internal interface INativeSession
{
    NativeAccountBinding Binding { get; }
    Task<string> GetTokenAsync(bool renew, CancellationToken ct);
}

internal sealed class NativeSession : INativeSession
{
    private readonly WebTokenRequest request;
    private readonly WebAccount account;
    private WebTokenRequestResult result;
    private long expires;
    public NativeAccountBinding Binding { get; private set; }

    private NativeSession(WebTokenRequest request, WebTokenRequestResult result, NativeClaims claims)
    {
        this.request = request;
        this.result = result;
        expires = claims.Expires;
        account = result.ResponseData[0].WebAccount;
        Binding = new(account.Id, claims.TenantId, claims.ObjectId, claims.UserName);
        NativePolicy.ValidateBinding(Binding);
    }

    public static async Task<NativeSession> OpenAsync(NativeRequest input, CancellationToken ct)
    {
        NativePolicy.ValidateRequest(input);
        var provider = await WebAuthenticationCoreManager.FindAccountProviderAsync(
            "https://login.microsoft.com", "organizations").AsTask(ct);
        if (provider is null)
            throw new NativeException("NATIVE_BROKER", "Windows work-account provider is unavailable. Use an interactive Windows user session with Outlook signed in.");
        var catalog = await WebAuthenticationCoreManager.FindAllAccountsAsync(provider, NativePolicy.ClientId).AsTask(ct);
        if (catalog.Status != FindAllWebAccountsStatus.Success)
            throw new NativeException("NATIVE_BROKER", "Windows account enumeration failed. Check the Windows work-account connection.");
        WebAccount? selected = null;
        if (!(input.Operation == "bind" && input.UseBrokerDefault))
        {
            var selector = input.Operation == "bind" ? input.AccountSelector! : input.Account!.AccountId;
            var matches = catalog.Accounts.Where(a => a.Id == selector ||
                a.UserName.Equals(selector, StringComparison.OrdinalIgnoreCase)).ToArray();

            // Broker handles may rotate. A unique username is only a locator; full claims still bind reads.
            if (matches.Length == 0 && input.Account is not null)
                matches = catalog.Accounts.Where(a => a.UserName.Equals(input.Account.UserName,
                    StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length != 1)
                throw new NativeException("NATIVE_ACCOUNT_UNAVAILABLE", "The selected Windows account is missing or ambiguous. Check Windows sign-in or register a new alias with --native-account.");
            selected = matches[0];
        }
        var request = new WebTokenRequest(provider, "", NativePolicy.ClientId);
        request.Properties["resource"] = NativePolicy.Resource;
        var result = selected is null
            ? await WebAuthenticationCoreManager.GetTokenSilentlyAsync(request).AsTask(ct)
            : await WebAuthenticationCoreManager.GetTokenSilentlyAsync(request, selected).AsTask(ct);
        EnsureSuccess(result);
        return new(request, result, NativePolicy.ReadClaims(result.ResponseData[0].Token, input.Account));
    }

    public async Task<string> GetTokenAsync(bool renew, CancellationToken ct)
    {
        if (renew || expires <= DateTimeOffset.UtcNow.AddMinutes(1).ToUnixTimeSeconds())
        {
            await result.InvalidateCacheAsync().AsTask(ct);
            var next = await WebAuthenticationCoreManager.GetTokenSilentlyAsync(request, account).AsTask(ct);
            EnsureSuccess(next);
            var claims = NativePolicy.ReadClaims(next.ResponseData[0].Token, Binding);
            result = next;
            expires = claims.Expires;
            Binding = Binding with { UserName = claims.UserName };
        }
        NativePolicy.ReadClaims(result.ResponseData[0].Token, Binding);
        return result.ResponseData[0].Token;
    }

    private static void EnsureSuccess(WebTokenRequestResult result)
    {
        if (result.ResponseStatus == WebTokenRequestStatus.Success && result.ResponseData.Count == 1) return;
        throw new NativeException("NATIVE_SIGN_IN", $"Windows broker returned {result.ResponseStatus}. Sign in to Outlook/Windows interactively, then retry; the module never opens sign-in UI.");
    }

    public override string ToString() => "[Native Outlook session; credentials redacted]";
}
