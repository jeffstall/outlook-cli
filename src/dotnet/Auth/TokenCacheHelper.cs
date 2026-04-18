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
///
/// FILE I/O SAFETY (2026-04 fix):
///   Previously used File.WriteAllBytesAsync/ReadAllBytesAsync directly, which caused
///   token cache corruption during .NET integration tests. The failure cascade:
///     1. Test A's CLI process writes the cache (slow, non-atomic File.WriteAllBytesAsync)
///     2. Test B's CLI process starts and reads the cache mid-write → partial/corrupt data
///     3. CryptoService.Decrypt fails → cache starts empty (no accounts)
///     4. MSAL AcquireTokenSilent returns null → "Could not acquire token" error
///     5. ALL subsequent tests fail because the token is gone
///
///   Fixed by using AtomicFileHelper for both reads and writes:
///     - Writes go to a temp file first, then atomically replace the target
///     - Reads use FileShare.ReadWrite|Delete and retry on transient IOException
///   This matches the Node.js implementation (token-cache.js line 101-106).
/// </summary>

using Microsoft.Identity.Client;
using Microsoft.M365Tool.Cli.Accounts;
using Microsoft.M365Tool.Common.Security;
using System.Runtime.InteropServices;

using Microsoft.M365Tool.Common;

namespace Microsoft.M365Tool.Cli.Auth;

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
                    // ReadAllBytesSafeAsync: opens with FileShare.ReadWrite|Delete and retries
                    // on transient IOException. This prevents "file in use" errors when a
                    // concurrent CLI process is atomically replacing the cache file.
                    // WHY: Integration tests spawn multiple CLI processes in rapid succession.
                    // Without safe reads, the reader blocks the writer's atomic replace,
                    // or gets a partial file. See AtomicFileHelper.cs for details.
                    var encryptedData = await AtomicFileHelper.ReadAllBytesSafeAsync(cacheFile);
                    var decrypted = CryptoService.Decrypt(encryptedData, passphrase);
                    args.TokenCache.DeserializeMsalV3(System.Text.Encoding.UTF8.GetBytes(decrypted));
                }
                catch (Exception ex)
                {
                    // Decryption failure = wrong passphrase, corrupt file, or file from
                    // a different machine (machine-derived passphrase won't match).
                    // Starting fresh means the user must re-authenticate, but it's safer
                    // than crashing or using stale tokens.
                    //
                    // WHY we don't throw here: MSAL's BeforeAccessAsync is called internally
                    // by MSAL before every token operation. If we throw, MSAL propagates the
                    // exception as a generic failure, losing the actionable error context.
                    // Instead, we log a clear message with fix instructions and let MSAL
                    // proceed with an empty cache. The caller (GraphClient.GetTokenAsync)
                    // will then fail with AUTH_NO_TOKEN which is a recognized error type.
                    Console.Error.WriteLine($"❌ Could not decrypt token cache for \"{accountAlias}\": {ex.Message}");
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

                // WriteAllBytesAtomicAsync: writes to a temp file first, then atomically
                // replaces the target. This prevents the corruption cascade described above.
                //
                // Each write uses a fresh random salt + IV (from CryptoService), so the
                // ciphertext is different even if the content hasn't changed. This is
                // important: it means we can't skip writes based on content comparison.
                //
                // WHY atomic writes matter here specifically:
                //   The token cache is the MOST critical shared file. If it's corrupted:
                //   - MSAL reads empty/partial data → cache starts fresh → no accounts
                //   - AcquireTokenSilent returns null → AUTH_NO_TOKEN error
                //   - User must re-run `auth login` (interactive browser flow)
                //   - ALL subsequent CLI commands fail until re-authenticated
                //   A corrupted last-results.json is annoying; a corrupted cache is fatal.
                await AtomicFileHelper.WriteAllBytesAtomicAsync(cacheFile, encryptedData);
                SetRestrictivePermissions(cacheFile);
            }
        });
    }

    /// <summary>
    /// Set restrictive file permissions on Unix systems (no-op on Windows).
    /// Cache files contain encrypted tokens — restrict to owner read/write only (0600).
    ///
    /// WHY no-op on Windows: Windows ACLs work differently from Unix permissions.
    /// The encrypted cache is already protected by NTFS user-level ACLs (only the
    /// owning user's profile directory is accessible). Additional hardening would
    /// require Windows-specific ACL manipulation, which is complex and brittle.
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
