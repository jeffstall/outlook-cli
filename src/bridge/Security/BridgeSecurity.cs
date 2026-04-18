using System.Security.Cryptography;
using System.Text;
using Microsoft.M365Tool.Common.Security;

namespace Microsoft.M365Tool.Bridge.Security;

/// <summary>
/// Security middleware for the COM Bridge HTTP server.
///
/// WHY APPLICATION-LAYER SECURITY (not TLS):
///   TLS requires certificate management (generation, trust store configuration, renewal)
///   that differs per OS. The bridge must work across Docker, WSL2, SSH tunnels, and
///   reverse proxies. Application-layer encryption (AES-256-GCM) makes HTTP a dumb pipe —
///   no cert management needed. See plan.md for the full rationale.
///
/// SECURITY MODEL:
///   1. HMAC-SHA256 request authentication: proves the client knows the shared secret
///   2. AES-256-GCM payload encryption: protects data in transit (uses CryptoService from Common)
///   3. Timestamp + nonce: prevents replay attacks
///   4. Access mode enforcement: read-only blocks write operations
///
/// HEADER FORMAT:
///   X-Bridge-Auth: hmac={hmac},ts={timestamp},nonce={nonce}
///   Request body: AES-256-GCM encrypted JSON (binary)
///   Response body: AES-256-GCM encrypted JSON (binary)
/// </summary>
public static class BridgeSecurity
{
    /// <summary>
    /// Maximum age of a request before it's rejected as stale.
    /// WHY 60 seconds: generous enough for network latency and clock skew,
    /// tight enough to make replay attacks impractical.
    /// </summary>
    private static readonly TimeSpan MaxTimestampAge = TimeSpan.FromSeconds(60);

    /// <summary>
    /// Recently seen nonces for replay detection.
    /// WHY in-memory (not persistent): nonces are short-lived (60s window).
    /// On bridge restart, the window resets — acceptable for this use case.
    /// </summary>
    private static readonly HashSet<string> _seenNonces = new();
    private static readonly object _nonceLock = new();

    /// <summary>
    /// Verify the HMAC signature on an incoming request.
    ///
    /// HMAC covers: method|path|timestamp|nonce
    /// This prevents tampering with any request metadata.
    /// The body is encrypted separately with AES-256-GCM which provides its own integrity.
    /// </summary>
    public static bool VerifyRequest(
        string method, string path, string authHeader, string secret, out string? error)
    {
        error = null;

        if (string.IsNullOrEmpty(authHeader))
        {
            error = "Missing X-Bridge-Auth header";
            return false;
        }

        // Parse header: hmac={hmac},ts={timestamp},nonce={nonce}
        var parts = new Dictionary<string, string>();
        foreach (var part in authHeader.Split(','))
        {
            var kv = part.Split('=', 2);
            if (kv.Length == 2) parts[kv[0].Trim()] = kv[1].Trim();
        }

        if (!parts.TryGetValue("hmac", out var clientHmac) ||
            !parts.TryGetValue("ts", out var tsStr) ||
            !parts.TryGetValue("nonce", out var nonce))
        {
            error = "Malformed X-Bridge-Auth header — expected hmac=...,ts=...,nonce=...";
            return false;
        }

        // WHY timestamp check: prevents replay of old captured requests.
        if (!long.TryParse(tsStr, out var timestamp))
        {
            error = "Invalid timestamp in auth header";
            return false;
        }

        var requestTime = DateTimeOffset.FromUnixTimeSeconds(timestamp);
        var age = DateTimeOffset.UtcNow - requestTime;
        if (age.Duration() > MaxTimestampAge)
        {
            error = $"Request too old ({age.TotalSeconds:F0}s). Max allowed: {MaxTimestampAge.TotalSeconds}s";
            return false;
        }

        // WHY nonce check: prevents replay of recent requests within the 60s window.
        lock (_nonceLock)
        {
            if (!_seenNonces.Add(nonce))
            {
                error = "Duplicate nonce — possible replay attack";
                return false;
            }
        }

        // Compute expected HMAC
        var message = $"{method}|{path}|{tsStr}|{nonce}";
        var expectedHmac = ComputeHmac(message, secret);

        // WHY FixedTimeEquals: prevents timing attacks where an attacker measures
        // response time to deduce correct HMAC bytes one at a time.
        if (!CryptographicOperations.FixedTimeEquals(
            Convert.FromBase64String(clientHmac),
            Convert.FromBase64String(expectedHmac)))
        {
            error = "HMAC verification failed — invalid shared secret";
            return false;
        }

        return true;
    }

    /// <summary>Compute HMAC-SHA256 of a message using the shared secret.</summary>
    public static string ComputeHmac(string message, string secret)
    {
        var key = Encoding.UTF8.GetBytes(secret);
        var data = Encoding.UTF8.GetBytes(message);
        var hash = HMACSHA256.HashData(key, data);
        return Convert.ToBase64String(hash);
    }

    /// <summary>
    /// Create the auth header value for a request (used by the CLI bridge client).
    /// </summary>
    public static string CreateAuthHeader(string method, string path, string secret)
    {
        var ts = DateTimeOffset.UtcNow.ToUnixTimeSeconds().ToString();
        var nonce = Convert.ToHexString(RandomNumberGenerator.GetBytes(16));
        var message = $"{method}|{path}|{ts}|{nonce}";
        var hmac = ComputeHmac(message, secret);
        return $"hmac={hmac},ts={ts},nonce={nonce}";
    }

    /// <summary>
    /// Encrypt a response payload with AES-256-GCM.
    /// WHY CryptoService.Encrypt: reuses the same proven encryption from token cache.
    /// Same PBKDF2 + AES-256-GCM, same binary format, same interop guarantees.
    /// </summary>
    public static byte[] EncryptPayload(string json, string secret)
    {
        return CryptoService.Encrypt(json, secret);
    }

    /// <summary>Decrypt a request payload with AES-256-GCM.</summary>
    public static string DecryptPayload(byte[] data, string secret)
    {
        return CryptoService.Decrypt(data, secret);
    }

    /// <summary>
    /// Check if an operation is allowed given the current access mode.
    ///
    /// WHY ENFORCED HERE (not in individual handlers):
    ///   Centralizing the check prevents any handler from accidentally allowing
    ///   a write operation in read-only mode. New handlers get protection automatically.
    /// </summary>
    public static bool IsOperationAllowed(string method, string path, bool readOnly)
    {
        if (!readOnly) return true; // Full access — everything allowed

        // In read-only mode, only GET requests are allowed
        // WHY method-based (not path-based): simpler, catches all write operations.
        // POST/PUT/PATCH/DELETE are all write operations in our API.
        return string.Equals(method, "GET", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Periodically clean up old nonces to prevent unbounded memory growth.
    /// Called on a timer from Program.cs.
    ///
    /// WHY not evict on every request: the lock contention isn't worth it for
    /// the low-traffic bridge. A periodic cleanup every 5 minutes is sufficient.
    /// </summary>
    public static void CleanupNonces()
    {
        lock (_nonceLock)
        {
            _seenNonces.Clear();
        }
    }
}
