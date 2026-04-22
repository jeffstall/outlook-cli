/// <summary>
/// AES-256-GCM encryption for token cache files.
///
/// Binary format (stored as a single byte array):
///   [salt: 32 bytes] [iv: 12 bytes] [authTag: 16 bytes] [ciphertext: variable]
///
/// Key derivation: PBKDF2 with SHA-512, 310,000 iterations (OWASP 2023 recommendation).
/// Each Encrypt() call generates a fresh random salt and IV, so identical plaintext
/// produces different ciphertext every time.
///
/// WHY PBKDF2-SHA512 (not Argon2id or scrypt):
///   PBKDF2 is available in .NET's standard library (Rfc2898DeriveBytes) and in Node.js
///   (crypto.pbkdf2). Argon2id would be stronger against GPU attacks but requires a
///   NuGet package in C# and a native addon in Node.js — unacceptable for a CLI tool
///   with zero-dependency goals. PBKDF2-SHA512 at 310K iterations meets OWASP 2023
///   minimums and is practical for interactive use (~300ms on typical hardware).
///
/// WHY SHA-512 (not SHA-256): PBKDF2-SHA512 is harder to parallelize on GPUs because
/// SHA-512 uses 64-bit operations that map poorly to GPU architectures. OWASP recommends
/// 600K iterations for SHA-256 but only 210K for SHA-512 — we use 310K for extra margin.
///
/// GCM's authentication tag (authTag) provides integrity — if any byte of the
/// encrypted file is modified, decryption will fail rather than silently returning garbage.
///
/// INTEROPERABILITY: The binary format is identical to the Node.js implementation
/// (src/node/security/crypto.js), so cache files encrypted by either version can be
/// decrypted by the other. This is verified by tests in test/shared/crypto-interop/.
/// </summary>

using System.Security.Cryptography;
using System.Text;

namespace Microsoft.M365Tool.Common.Security;

public static class CryptoService
{
    private const int IvLength = 12;        // 96-bit IV for GCM (NIST SP 800-38D recommended)
    private const int SaltLength = 32;      // 256-bit salt for PBKDF2
    private const int TagLength = 16;       // 128-bit GCM authentication tag
    private const int KeyLength = 32;       // 256-bit key for AES-256
    private const int Pbkdf2Iterations = 310_000; // OWASP 2023 minimum for SHA-512 is 210K

    /// <summary>
    /// Derive an AES-256 key from a passphrase and salt using PBKDF2-SHA512.
    /// The high iteration count makes brute-force attacks impractical even
    /// if the encrypted cache file is stolen.
    ///
    /// CROSS-RUNTIME: Node.js equivalent is crypto.pbkdf2Sync() in crypto.js.
    /// Both use UTF-8 encoding for the passphrase and identical parameters
    /// (SHA-512, 310K iterations, 32-byte output) to produce the same key.
    /// </summary>
    private static byte[] DeriveKey(string passphrase, byte[] salt)
    {
        // WHY static Pbkdf2 instead of Rfc2898DeriveBytes constructor:
        // The constructor was deprecated in .NET 10 (SYSLIB0060) because it originally
        // defaulted to SHA-1 and required IDisposable lifetime management. The static
        // method is allocation-free, explicitly parameterized, and recommended by both
        // OWASP and Microsoft.
        return Rfc2898DeriveBytes.Pbkdf2(
            Encoding.UTF8.GetBytes(passphrase),
            salt,
            Pbkdf2Iterations,
            HashAlgorithmName.SHA512,
            KeyLength);
    }

    /// <summary>
    /// Encrypt plaintext with AES-256-GCM.
    /// </summary>
    /// <param name="plaintext">UTF-8 string to encrypt (typically serialized MSAL cache JSON).</param>
    /// <param name="passphrase">Passphrase for key derivation.</param>
    /// <returns>Binary blob: salt(32) + iv(12) + authTag(16) + ciphertext.</returns>
    /// <exception cref="ArgumentException">Thrown when passphrase is null or empty.</exception>
    public static byte[] Encrypt(string plaintext, string passphrase)
    {
        if (string.IsNullOrEmpty(passphrase))
            throw new ArgumentException("Passphrase is required for encryption", nameof(passphrase));

        // Fresh random salt and IV for every encrypt call — critical for security.
        // Reusing salt+IV with the same key would compromise GCM confidentiality.
        var salt = RandomNumberGenerator.GetBytes(SaltLength);
        var iv = RandomNumberGenerator.GetBytes(IvLength);
        var key = DeriveKey(passphrase, salt);

        var plaintextBytes = Encoding.UTF8.GetBytes(plaintext);
        var ciphertext = new byte[plaintextBytes.Length];
        var tag = new byte[TagLength];

        using var aesGcm = new AesGcm(key, TagLength);
        aesGcm.Encrypt(iv, plaintextBytes, ciphertext, tag);

        // Pack everything into a single buffer for file storage.
        // Order matters — Decrypt() reads bytes at fixed offsets.
        // Must match Node.js layout: salt + iv + tag + ciphertext
        var result = new byte[SaltLength + IvLength + TagLength + ciphertext.Length];
        Buffer.BlockCopy(salt, 0, result, 0, SaltLength);
        Buffer.BlockCopy(iv, 0, result, SaltLength, IvLength);
        Buffer.BlockCopy(tag, 0, result, SaltLength + IvLength, TagLength);
        Buffer.BlockCopy(ciphertext, 0, result, SaltLength + IvLength + TagLength, ciphertext.Length);

        return result;
    }

    /// <summary>
    /// Decrypt data encrypted by <see cref="Encrypt"/>.
    /// </summary>
    /// <param name="data">Encrypted blob (binary).</param>
    /// <param name="passphrase">Same passphrase used for encryption.</param>
    /// <returns>Decrypted UTF-8 plaintext.</returns>
    /// <exception cref="ArgumentException">Thrown when passphrase is null or empty.</exception>
    /// <exception cref="CryptographicException">Thrown when passphrase is wrong or data was tampered with.</exception>
    public static string Decrypt(byte[] data, string passphrase)
    {
        if (string.IsNullOrEmpty(passphrase))
            throw new ArgumentException("Passphrase is required for decryption", nameof(passphrase));

        // Validate minimum size: must have at least salt + iv + tag
        var minLength = SaltLength + IvLength + TagLength;
        if (data.Length < minLength)
            throw new CryptographicException("Invalid encrypted data: too short");

        // Extract components at fixed offsets (must match Encrypt() layout)
        var salt = data.AsSpan(0, SaltLength).ToArray();
        var iv = data.AsSpan(SaltLength, IvLength).ToArray();
        var tag = data.AsSpan(SaltLength + IvLength, TagLength).ToArray();
        var ciphertext = data.AsSpan(SaltLength + IvLength + TagLength).ToArray();

        // Re-derive the same key from passphrase + stored salt
        var key = DeriveKey(passphrase, salt);
        var plaintext = new byte[ciphertext.Length];

        try
        {
            using var aesGcm = new AesGcm(key, TagLength);
            aesGcm.Decrypt(iv, ciphertext, tag, plaintext);
            return Encoding.UTF8.GetString(plaintext);
        }
        catch (CryptographicException)
        {
            // GCM authentication failure = wrong passphrase or tampered data.
            throw new CryptographicException("Decryption failed: invalid passphrase or tampered data");
        }
    }

    /// <summary>
    /// Get the passphrase for encrypting a specific account's token cache.
    ///
    /// Priority:
    ///   1. OUTLOOK_CLI_PASSPHRASE env var — use this in CI/shared environments
    ///   2. Machine-derived string — zero-config convenience for personal machines
    ///
    /// The machine-derived passphrase ties the cache to a specific user + machine + account.
    /// If you copy the cache file to another machine, it won't decrypt (by design).
    /// </summary>
    /// <param name="accountAlias">Account name, included in the derivation to prevent
    /// cross-account decryption if someone copies cache files between accounts.</param>
    public static string GetPassphrase(string accountAlias = "default")
    {
        var envPassphrase = Environment.GetEnvironmentVariable("OUTLOOK_CLI_PASSPHRASE");
        if (!string.IsNullOrEmpty(envPassphrase))
            return envPassphrase;

        // Machine-derived passphrase — unique per user/machine/account combination.
        // Must match the Node.js format: "outlook-cli:{user}@{host}:{alias}"
        // Use Dns.GetHostName() instead of Environment.MachineName to preserve
        // original casing — Environment.MachineName uppercases on Windows.
        var host = System.Net.Dns.GetHostName();
        var user = Environment.UserName;
        return $"outlook-cli:{user}@{host}:{accountAlias}";
    }
}
