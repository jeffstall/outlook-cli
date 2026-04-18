/// <summary>
/// Authentication flows for Microsoft identity platform.
///
/// Two flows are supported, chosen at login time:
///
/// 1. INTERACTIVE (PKCE) — Default on machines with a browser.
///    - Starts a localhost HTTP server on the redirect port
///    - Opens browser → Microsoft login page (handles 2FA on their end)
///    - Microsoft redirects back to localhost with an auth code
///    - Code is exchanged for tokens using PKCE verifier (no client secret needed)
///
/// 2. DEVICE CODE — For headless VMs without a browser (--device-code flag).
///    - Requests a one-time code from Microsoft
///    - User enters code at https://microsoft.com/devicelogin on any device
///    - CLI polls Microsoft until the user completes authentication
///
/// Both flows end with MSAL caching an access token + refresh token in the
/// encrypted cache (TokenCacheHelper → CryptoService).
///
/// IMPORTANT: MSAL has scenarios where the device code callback receives
/// incomplete values when the server returns an error instead of a device code.
/// The pre-flight check (PreflightDeviceCodeCheckAsync) works around this by hitting
/// the endpoint directly first to get actionable error messages.
/// </summary>

using System.Diagnostics;
using System.Net;
using System.Runtime.InteropServices;
using System.Web;
using Microsoft.Identity.Client;

namespace Microsoft.M365Tool.Cli.Auth;

/// <summary>
/// Exception thrown when the pre-flight device code check detects an authority mismatch
/// that can be auto-corrected by retrying with a different tenant.
/// </summary>
public class AuthorityMismatchException : Exception
{
    /// <summary>
    /// The correct tenant to use (e.g., "consumers" or "organizations").
    /// </summary>
    public string CorrectTenant { get; }

    public AuthorityMismatchException(string correctTenant, string message)
        : base(message)
    {
        CorrectTenant = correctTenant;
    }
}

public static class AuthFlows
{
    /// <summary>
    /// Interactive login using PKCE with a localhost callback server.
    ///
    /// Flow order:
    ///   1. MSAL handles PKCE challenge/verifier generation internally
    ///   2. Opens system browser to the Microsoft login URL
    ///   3. User authenticates (including 2FA) on Microsoft's page
    ///   4. Microsoft redirects to localhost with an authorization code
    ///   5. MSAL exchanges code for access/refresh tokens
    ///   6. Tokens are cached via the cache plugin
    /// </summary>
    public static async Task<AuthenticationResult> InteractiveLoginAsync(IPublicClientApplication app, string[]? scopes = null)
    {
        Console.WriteLine("\nOpening browser for Microsoft login...");
        var loginScopes = scopes ?? MsalClientFactory.Scopes;

        try
        {
            var result = await app
                .AcquireTokenInteractive(loginScopes)
                .WithUseEmbeddedWebView(false)
                .ExecuteAsync();

            return result;
        }
        catch (MsalServiceException ex) when (ex.ErrorCode == "access_denied")
        {
            throw new Exception("Authentication was cancelled or access was denied.");
        }
    }

    /// <summary>
    /// Device code login — for headless environments (VMs without a browser).
    ///
    /// Flow order:
    ///   1. Pre-flight: Hit device code endpoint directly to catch config errors
    ///   2. If pre-flight detects authority mismatch, throw AuthorityMismatchException
    ///      so the caller can retry with the right tenant
    ///   3. Call MSAL AcquireTokenWithDeviceCode with our callback
    ///   4. Callback displays the code + URL for the user
    ///   5. User goes to microsoft.com/devicelogin on ANY device and enters the code
    ///   6. MSAL polls Microsoft until auth completes
    ///   7. Tokens are cached via the cache plugin
    /// </summary>
    /// <param name="app">MSAL PublicClientApplication.</param>
    /// <param name="verbose">Whether to show verbose error output.</param>
    public static async Task<AuthenticationResult> DeviceCodeLoginAsync(IPublicClientApplication app, bool verbose = false, string[]? scopes = null)
    {
        var loginScopes = scopes ?? MsalClientFactory.Scopes;

        // STEP 1: Pre-flight diagnostic.
        // Why we do this: MSAL may call deviceCodeCallback with incomplete values when
        // the server returns an error. Our pre-flight catches the actual error.
        var clientId = app.AppConfig.ClientId;
        var authority = app.Authority ?? "https://login.microsoftonline.com/common";

        var correctTenant = await PreflightDeviceCodeCheckAsync(clientId, authority, loginScopes, verbose);

        // STEP 2: If the pre-flight detected the wrong authority, signal the caller to retry.
        if (correctTenant != null)
        {
            throw new AuthorityMismatchException(correctTenant,
                $"Authority mismatch — retrying with /{correctTenant}");
        }

        // STEP 3: Proceed with MSAL device code flow.
        var result = await app
            .AcquireTokenWithDeviceCode(loginScopes, deviceCodeResult =>
            {
                if (string.IsNullOrEmpty(deviceCodeResult.UserCode) && string.IsNullOrEmpty(deviceCodeResult.Message))
                {
                    Console.Error.WriteLine("\n❌ Failed to obtain a device code from Microsoft.");
                    Console.Error.WriteLine("   Run with --verbose for details.\n");
                    return Task.CompletedTask;
                }

                // Display the device code to the user
                Console.WriteLine();
                Console.WriteLine(new string('─', 50));
                Console.WriteLine("📱 Device Code Authentication");
                Console.WriteLine(new string('─', 50));

                if (!string.IsNullOrEmpty(deviceCodeResult.Message))
                {
                    Console.WriteLine(deviceCodeResult.Message);
                }
                else
                {
                    var uri = deviceCodeResult.VerificationUrl?.ToString() ?? "https://microsoft.com/devicelogin";
                    Console.WriteLine($"To sign in, open a browser and go to: {uri}");
                    Console.WriteLine($"Enter the code: {deviceCodeResult.UserCode}");
                }

                Console.WriteLine(new string('─', 50));
                Console.WriteLine();

                return Task.CompletedTask;
            })
            .ExecuteAsync();

        return result;
    }

    /// <summary>
    /// Pre-flight check: hit the device code endpoint directly via raw HTTP.
    ///
    /// Why this exists:
    ///   MSAL's DeviceCodeClient may destructure the server response looking for device code
    ///   fields. If the server returns an error response, all those fields are undefined/null.
    ///   MSAL then calls deviceCodeCallback with incomplete values.
    ///
    ///   By hitting the endpoint directly first, we can:
    ///   1. Show the actual AADSTS error code and description
    ///   2. Auto-detect authority mismatches and correct them
    ///   3. Provide targeted fix instructions for common misconfigurations
    /// </summary>
    /// <returns>
    /// The correct tenant string (e.g., "consumers", "organizations") if auto-correction
    /// is needed, or null if the pre-flight passed.
    /// </returns>
    private static async Task<string?> PreflightDeviceCodeCheckAsync(
        string clientId, string authority, string[] scopes, bool verbose)
    {
        var deviceCodeEndpoint = $"{authority.TrimEnd('/')}/oauth2/v2.0/devicecode";

        try
        {
            using var httpClient = new HttpClient();
            var content = new FormUrlEncodedContent(new Dictionary<string, string>
            {
                ["client_id"] = clientId,
                ["scope"] = string.Join(" ", scopes)
            });

            var response = await httpClient.PostAsync(deviceCodeEndpoint, content);

            if (!response.IsSuccessStatusCode)
            {
                string errBodyJson;
                try
                {
                    errBodyJson = await response.Content.ReadAsStringAsync();
                }
                catch
                {
                    errBodyJson = "{}";
                }

                Dictionary<string, string>? errBody = null;
                try
                {
                    errBody = System.Text.Json.JsonSerializer.Deserialize(errBodyJson, OutlookCliJsonContext.Default.DictionaryStringString);
                }
                catch
                {
                    errBody = new Dictionary<string, string>();
                }

                var desc = errBody?.GetValueOrDefault("error_description")
                    ?? errBody?.GetValueOrDefault("error")
                    ?? $"HTTP {(int)response.StatusCode}";
                var firstLine = desc.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None)[0];
                var error = errBody?.GetValueOrDefault("error") ?? "unknown";

                // AUTHORITY AUTO-CORRECTION
                // AADSTS9002346: App is for personal accounts only → use /consumers
                // AADSTS50194: App is for org accounts only → use /organizations
                if (desc.Contains("AADSTS9002346") || desc.Contains("/consumers"))
                {
                    Console.WriteLine("ℹ  App is configured for personal accounts — switching to /consumers endpoint.");
                    return "consumers";
                }
                if (desc.Contains("AADSTS50194") || desc.Contains("/organizations"))
                {
                    Console.WriteLine("ℹ  App is configured for organization accounts — switching to /organizations endpoint.");
                    return "organizations";
                }

                // NON-RECOVERABLE ERRORS — show guidance for common misconfigurations
                Console.Error.WriteLine($"\n❌ Microsoft rejected the device code request:");
                Console.Error.WriteLine($"   {firstLine}");

                if (desc.Contains("AADSTS700016") || desc.Contains("not found in the directory"))
                {
                    Console.Error.WriteLine("\n   Fix: The Application (client) ID was not found.");
                    Console.Error.WriteLine("   Verify --client-id matches the value on your App Registration overview page.");
                }
                else if (desc.Contains("AADSTS700038") || desc.Contains("not a valid application"))
                {
                    Console.Error.WriteLine("\n   Fix: The client ID is not a valid application identifier.");
                    Console.Error.WriteLine("   Copy the exact Application (client) ID from App registrations → Overview.");
                }
                else if (desc.Contains("AADSTS7000218") || error == "unauthorized_client")
                {
                    Console.Error.WriteLine("\n   Fix: In Microsoft Entra ID → App registrations → Authentication:");
                    Console.Error.WriteLine("   Set \"Allow public client flows\" to Yes, then click Save.");
                }
                else if (error == "invalid_client")
                {
                    Console.Error.WriteLine("\n   Fix: Verify the --client-id matches the Application (client) ID");
                    Console.Error.WriteLine("   in your App Registration overview page.");
                }
                else if (error == "invalid_scope")
                {
                    Console.Error.WriteLine("\n   Fix: Add the required API permissions (Mail.Read, Mail.ReadWrite,");
                    Console.Error.WriteLine("   Calendars.Read, Calendars.ReadWrite, User.Read) under API permissions.");
                }

                if (verbose)
                {
                    Console.Error.WriteLine($"\n   Full error response: {errBodyJson}");
                }

                Console.Error.WriteLine();
                throw new Exception($"Device code request failed: {error} — {firstLine}");
            }

            // If we get here, the endpoint returned 200 with a valid device code.
            // We discard it — MSAL will request its own. We just wanted to verify
            // the endpoint works before handing off to MSAL.
        }
        catch (Exception ex) when (
            !ex.Message.StartsWith("Device code request failed:") &&
            ex is not AuthorityMismatchException)
        {
            // Network error (DNS failure, timeout, etc.) — let MSAL try anyway.
            // The pre-flight is a best-effort diagnostic, not a gate.
            if (verbose)
            {
                Console.Error.WriteLine($"Pre-flight check failed (non-fatal): {ex.Message}");
            }
        }

        return null;
    }

    /// <summary>
    /// Open a URL in the default browser (cross-platform).
    /// Non-fatal if it fails — the URL is also printed to the console.
    /// </summary>
    public static void OpenBrowser(string url)
    {
        try
        {
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
            {
                // empty title required for start with quoted URL
                Process.Start(new ProcessStartInfo("cmd", $"/c start \"\" \"{url}\"") { CreateNoWindow = true });
            }
            else if (RuntimeInformation.IsOSPlatform(OSPlatform.OSX))
            {
                Process.Start("open", url);
            }
            else
            {
                // Linux — requires xdg-utils
                Process.Start("xdg-open", url);
            }
        }
        catch
        {
            // Non-fatal — user can manually navigate to the URL printed above
        }
    }
}
