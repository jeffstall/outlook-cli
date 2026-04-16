/// <summary>
/// Encrypted token cache plugin for MSAL.
///
/// MSAL uses a serialization interface with two hooks:
///   - BeforeAccessAsync: called BEFORE any token operation → decrypt from disk
///   - AfterAccessAsync:  called AFTER any token operation  → encrypt to disk
///
/// Each account gets its own file: ~/.outlook-cli/cache-{alias}.enc
/// The file contains: salt(32) + iv(16) + authTag(16) + ciphertext (AES-256-GCM)
///
/// The passphrase is derived from either:
///   1. OUTLOOK_CLI_PASSPHRASE env var (recommended for shared/CI environments)
///   2. Machine-derived string: username + hostname + account alias (zero-config default)
///
/// INTEROPERABILITY: The encrypted file format is identical to the Node.js implementation
/// (token-cache.js + crypto.js), so cache files are portable between implementations.
///
/// This is NOT a general-purpose key-value cache — it stores the serialized
/// MSAL token cache which includes access tokens, refresh tokens, and account metadata.
/// </summary>

using Microsoft.Identity.Client;
using OutlookCli.Accounts;
using OutlookCli.Security;
using System.Runtime.InteropServices;

namespace OutlookCli.Auth;

public static class TokenCacheHelper
{
    /// <summary>
    /// Enable encrypted serialization on an MSAL token cache.
    ///
    /// Hooks BeforeAccessAsync (decrypt from disk) and AfterAccessAsync (encrypt to disk)
    /// on the provided application's token cache.
    /// </summary>
    /// <param name="app">MSAL PublicClientApplication whose cache to serialize.</param>
    /// <param name="accountAlias">Account nickname, used to derive file path and passphrase.</param>
    public static void EnableSerialization(IPublicClientApplication app, string accountAlias)
    {
        var configDir = AccountManager.Instance.ConfigDir;
        var cacheFile = Path.Combine(configDir, $"cache-{accountAlias}.enc");
        var passphrase = CryptoService.GetPassphrase(accountAlias);

        app.UserTokenCache.SetBeforeAccessAsync(async (TokenCacheNotificationArgs args) =>
        {
            if (File.Exists(cacheFile))
            {
                try
                {
                    var encryptedData = await File.ReadAllBytesAsync(cacheFile);
                    var decrypted = CryptoService.Decrypt(encryptedData, passphrase);
                    args.TokenCache.DeserializeMsalV3(System.Text.Encoding.UTF8.GetBytes(decrypted));
                }
                catch (Exception ex)
                {
                    // Decryption failure = wrong passphrase, corrupt file, or file from
                    // a different machine (machine-derived passphrase won't match).
                    // Starting fresh means the user must re-authenticate, but it's safer
                    // than crashing or using stale tokens.
                    Console.Error.WriteLine($"Warning: Could not decrypt token cache for \"{accountAlias}\": {ex.Message}");
                    Console.Error.WriteLine("Starting with empty cache. You will need to re-authenticate.");
                    Console.Error.WriteLine($"Fix: Run `outlook-cli auth login --account {accountAlias}` to re-authenticate.");
                }
            }
        });

        app.UserTokenCache.SetAfterAccessAsync(async (TokenCacheNotificationArgs args) =>
        {
            if (args.HasStateChanged)
            {
                var serialized = args.TokenCache.SerializeMsalV3();
                var serializedString = System.Text.Encoding.UTF8.GetString(serialized);
                var encryptedData = CryptoService.Encrypt(serializedString, passphrase);
                // Each write uses a fresh random salt + IV (from CryptoService), so the
                // ciphertext is different even if the content hasn't changed.
                await File.WriteAllBytesAsync(cacheFile, encryptedData);
                SetRestrictivePermissions(cacheFile);
            }
        });
    }

    /// <summary>
    /// Set restrictive file permissions on Unix systems (no-op on Windows).
    /// Cache files contain encrypted tokens — restrict to owner read/write only (0600).
    /// </summary>
    private static void SetRestrictivePermissions(string filePath)
    {
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
            return;
        try
        {
            File.SetUnixFileMode(filePath, UnixFileMode.UserRead | UnixFileMode.UserWrite);
        }
        catch
        {
            // Best-effort: don't crash if chmod fails (e.g., unsupported filesystem)
        }
    }
}
