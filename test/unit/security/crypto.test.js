/**
 * Tests for src/node/security/crypto.js — AES-256-GCM Encryption
 *
 * PURPOSE:
 *   Validate the at-rest encryption used for MSAL token cache files
 *   (~/.outlook-cli/cache-{alias}.enc). The crypto module is security-critical: a bug here could
 *   leak OAuth tokens or silently corrupt cached credentials.
 *
 * WHAT IS TESTED:
 *   - Encrypt/decrypt roundtrip for various payloads (strings, JSON, unicode, empty, binary, 1MB)
 *   - Random IV/salt per encryption (same plaintext → different ciphertext)
 *   - Wrong passphrase → authentication failure (not silent corruption)
 *   - Tampered/corrupted ciphertext → authentication failure
 *   - Input validation (empty passphrase, too-short data)
 *   - Machine-derived passphrase generation via getPassphrase()
 *
 * HOW TO DEBUG:
 *   Tests use REAL encryption (not mocks) — each test runs actual PBKDF2 key derivation with 310K
 *   iterations, so expect ~300ms per test. Binary format is: salt(32) + iv(16) + authTag(16) +
 *   ciphertext. If a roundtrip test fails, check that encrypt() output length equals 64 +
 *   Buffer.byteLength(plaintext, 'utf8'). If a tamper test passes unexpectedly, the auth tag check
 *   may be disabled.
 *
 * RELATED FILES:
 *   - src/node/security/crypto.js        — implementation under test
 *   - src/node/auth/token-cache.js       — reads/writes encrypted cache files
 *   - src/dotnet/.../EncryptionService.cs — C# interop (same binary format)
 */
import { describe, it, expect } from 'vitest';
import { randomBytes } from 'crypto';
import { encrypt, decrypt, getPassphrase } from '../../../src/node/security/crypto.js';

// ── AES-256-GCM Encrypt/Decrypt ──────────────────────────────────────────────────────────────────
describe('AES-256-GCM Crypto', () => {
  const passphrase = 'test-passphrase-for-unit-tests';

  // Basic smoke test: if this fails, the entire encrypt/decrypt pipeline is broken — check PBKDF2
  // params, GCM cipher mode, and buffer layout.
  it('should encrypt and decrypt a string (roundtrip)', () => {
    const plaintext = 'Hello, this is a secret message!';
    const encrypted = encrypt(plaintext, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe(plaintext);
  });

  // MSAL token caches are serialized JSON. This verifies that JSON structure (curly braces,
  // colons, quotes) survives the roundtrip intact.
  it('should encrypt and decrypt JSON data', () => {
    const data = JSON.stringify({ accessToken: 'abc123', refreshToken: 'def456' });
    const encrypted = encrypt(data, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(JSON.parse(decrypted)).toEqual({ accessToken: 'abc123', refreshToken: 'def456' });
  });

  // GCM security requires a unique (salt, IV) pair per encryption. Reusing an IV with the same key
  // completely breaks confidentiality. This catches accidental use of static/zero IVs.
  it('should produce different ciphertext each time (random IV/salt)', () => {
    const plaintext = 'same message';
    const encrypted1 = encrypt(plaintext, passphrase);
    const encrypted2 = encrypt(plaintext, passphrase);
    expect(encrypted1.equals(encrypted2)).toBe(false);
  });

  // A wrong passphrase must throw, not return garbage. Silent decryption to wrong data would cause
  // MSAL to use corrupted tokens or crash later.
  it('should fail with wrong passphrase', () => {
    const plaintext = 'secret data';
    const encrypted = encrypt(plaintext, passphrase);
    expect(() => decrypt(encrypted, 'wrong-passphrase')).toThrow('Decryption failed');
  });

  // GCM's 128-bit auth tag must detect even single-bit tampering in the ciphertext region. Without
  // this, an attacker could modify cached tokens.
  it('should detect tampered ciphertext', () => {
    const plaintext = 'important data';
    const encrypted = encrypt(plaintext, passphrase);

    // Tamper with a byte in the ciphertext area (after salt+iv+tag = 64 bytes)
    const tampered = Buffer.from(encrypted);
    if (tampered.length > 65) {
      tampered[65] ^= 0xFF;
    }

    expect(() => decrypt(tampered, passphrase)).toThrow();
  });

  // An empty passphrase would derive a valid key from nothing, effectively storing tokens
  // unprotected. Both encrypt and decrypt must reject it.
  it('should reject empty passphrase', () => {
    expect(() => encrypt('data', '')).toThrow('Passphrase is required');
    expect(() => decrypt(Buffer.alloc(100), '')).toThrow('Passphrase is required');
  });

  // The binary format requires at least 64 bytes (32 salt + 16 IV + 16 tag). Shorter buffers
  // cannot contain valid encrypted data and must be rejected before attempting decryption to avoid
  // cryptic Node.js errors.
  it('should reject too-short data', () => {
    expect(() => decrypt(Buffer.alloc(10), passphrase)).toThrow('too short');
  });

  // 100KB payload: catches buffer-size assumptions or chunking bugs in the AES-GCM stream. Real
  // MSAL caches grow with multiple accounts/tokens.
  it('should handle large payloads', () => {
    const largePlaintext = 'x'.repeat(100_000);
    const encrypted = encrypt(largePlaintext, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe(largePlaintext);
  });

  // Token caches may contain display names with CJK characters, emoji, or accented Latin. Verifies
  // UTF-8 encoding/decoding is handled correctly through the encrypt → Buffer → decrypt pipeline.
  it('should handle unicode content', () => {
    const plaintext = '日本語テスト 🎉 émojis and spëcial chars: < > & " \'';
    const encrypted = encrypt(plaintext, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe(plaintext);
  });

  // Verify 1MB payload encrypts/decrypts correctly — exercises buffer handling for realistic token
  // cache sizes (large MSAL caches with many accounts)
  it('should encrypt and decrypt a 1MB payload', () => {
    const largePlaintext = 'A'.repeat(1_000_000);
    const encrypted = encrypt(largePlaintext, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe(largePlaintext);
    expect(decrypted.length).toBe(1_000_000);
  });

  // Empty plaintext is a valid edge case — e.g. an empty token cache file
  it('should encrypt and decrypt empty string payload', () => {
    const encrypted = encrypt('', passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe('');
  });

  // Binary-like data: ensure random byte content survives the UTF-8 roundtrip when the plaintext
  // is a base64-encoded binary blob
  it('should handle binary-like data via base64 encoding', () => {
    const binaryData = randomBytes(1024);
    const base64Str = binaryData.toString('base64');
    const encrypted = encrypt(base64Str, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe(base64Str);
    expect(Buffer.from(decrypted, 'base64')).toEqual(binaryData);
  });

  // Wrong passphrase must throw — not silently return garbage. GCM's auth tag ensures integrity:
  // wrong key → authentication failure.
  it('should throw a descriptive error with wrong passphrase', () => {
    const plaintext = 'sensitive credentials';
    const encrypted = encrypt(plaintext, passphrase);
    expect(() => decrypt(encrypted, 'completely-wrong-passphrase')).toThrow('Decryption failed');
  });

  // Corrupted ciphertext must throw — verifies GCM integrity protection. Flipping bits in the
  // ciphertext portion should trigger auth tag mismatch.
  it('should throw when ciphertext is corrupted', () => {
    const plaintext = 'data to protect';
    const encrypted = encrypt(plaintext, passphrase);

    // Corrupt multiple bytes in the ciphertext region (after salt+iv+tag = 64 bytes)
    const corrupted = Buffer.from(encrypted);
    for (let i = 64; i < Math.min(corrupted.length, 74); i++) {
      corrupted[i] ^= 0xFF;
    }

    expect(() => decrypt(corrupted, passphrase)).toThrow();
  });

  // Encrypt the same text twice → different ciphertext each time. This validates that fresh random
  // salt and IV are used per call, which is critical for GCM security (IV reuse breaks
  // confidentiality).
  it('should produce different salt and IV each encryption (structural check)', () => {
    const plaintext = 'identical input';
    const enc1 = encrypt(plaintext, passphrase);
    const enc2 = encrypt(plaintext, passphrase);

    // Salt is first 32 bytes — should differ
    const salt1 = enc1.subarray(0, 32);
    const salt2 = enc2.subarray(0, 32);
    expect(salt1.equals(salt2)).toBe(false);

    // IV is bytes 32-48 — should differ
    const iv1 = enc1.subarray(32, 48);
    const iv2 = enc2.subarray(32, 48);
    expect(iv1.equals(iv2)).toBe(false);

    // Both should still decrypt to the same plaintext
    expect(decrypt(enc1, passphrase)).toBe(plaintext);
    expect(decrypt(enc2, passphrase)).toBe(plaintext);
  });
});

// ── Passphrase Derivation ────────────────────────────────────────────────────────────────────────
describe('getPassphrase', () => {
  // OUTLOOK_CLI_PASSPHRASE env var is the explicit override — CI pipelines and Docker containers
  // use it when machine-id is unavailable or unstable.
  it('should return env var passphrase when set', () => {
    const original = process.env.OUTLOOK_CLI_PASSPHRASE;
    process.env.OUTLOOK_CLI_PASSPHRASE = 'env-passphrase';
    expect(getPassphrase('test')).toBe('env-passphrase');
    if (original) {
      process.env.OUTLOOK_CLI_PASSPHRASE = original;
    } else {
      delete process.env.OUTLOOK_CLI_PASSPHRASE;
    }
  });

  // Without the env var, getPassphrase() builds a deterministic string from machine identity +
  // alias. The "outlook-cli:" prefix and ":alias" suffix must appear so the passphrase is
  // reproducible across CLI invocations.
  it('should return machine-derived passphrase when env var not set', () => {
    const original = process.env.OUTLOOK_CLI_PASSPHRASE;
    delete process.env.OUTLOOK_CLI_PASSPHRASE;
    const result = getPassphrase('myaccount');
    expect(result).toContain('outlook-cli:');
    expect(result).toContain(':myaccount');
    if (original) {
      process.env.OUTLOOK_CLI_PASSPHRASE = original;
    }
  });

  // Each account alias must derive a unique passphrase so that cache files are independently
  // encrypted — compromising one alias's key must not expose another alias's tokens.
  it('should produce different passphrases for different aliases', () => {
    const original = process.env.OUTLOOK_CLI_PASSPHRASE;
    delete process.env.OUTLOOK_CLI_PASSPHRASE;
    const p1 = getPassphrase('account1');
    const p2 = getPassphrase('account2');
    expect(p1).not.toBe(p2);
    if (original) {
      process.env.OUTLOOK_CLI_PASSPHRASE = original;
    }
  });
});
