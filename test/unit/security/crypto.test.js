/**
 * Tests for src/node/security/crypto.js — AES-256-GCM Encryption
 *
 * The crypto module provides at-rest encryption for MSAL token cache files.
 * It uses AES-256-GCM with PBKDF2 key derivation (310K iterations, SHA-512).
 *
 * These tests verify:
 * - Encrypt/decrypt roundtrip for various payloads (strings, JSON, unicode)
 * - Random IV/salt per encryption (same plaintext → different ciphertext)
 * - Wrong passphrase → authentication failure (not silent corruption)
 * - Tampered ciphertext → authentication failure
 * - Input validation (empty passphrase, too-short data)
 * - Large payload handling (up to 1MB)
 * - Binary data handling (random byte buffers)
 * - Machine-derived passphrase generation via getPassphrase()
 *
 * Related: src/node/auth/token-cache.js (reads/writes encrypted cache files)
 */
import { describe, it, expect } from 'vitest';
import { randomBytes } from 'crypto';
import { encrypt, decrypt, getPassphrase } from '../../../src/node/security/crypto.js';

describe('AES-256-GCM Crypto', () => {
  const passphrase = 'test-passphrase-for-unit-tests';

  it('should encrypt and decrypt a string (roundtrip)', () => {
    const plaintext = 'Hello, this is a secret message!';
    const encrypted = encrypt(plaintext, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe(plaintext);
  });

  it('should encrypt and decrypt JSON data', () => {
    const data = JSON.stringify({ accessToken: 'abc123', refreshToken: 'def456' });
    const encrypted = encrypt(data, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(JSON.parse(decrypted)).toEqual({ accessToken: 'abc123', refreshToken: 'def456' });
  });

  it('should produce different ciphertext each time (random IV/salt)', () => {
    const plaintext = 'same message';
    const encrypted1 = encrypt(plaintext, passphrase);
    const encrypted2 = encrypt(plaintext, passphrase);
    expect(encrypted1.equals(encrypted2)).toBe(false);
  });

  it('should fail with wrong passphrase', () => {
    const plaintext = 'secret data';
    const encrypted = encrypt(plaintext, passphrase);
    expect(() => decrypt(encrypted, 'wrong-passphrase')).toThrow('Decryption failed');
  });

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

  it('should reject empty passphrase', () => {
    expect(() => encrypt('data', '')).toThrow('Passphrase is required');
    expect(() => decrypt(Buffer.alloc(100), '')).toThrow('Passphrase is required');
  });

  it('should reject too-short data', () => {
    expect(() => decrypt(Buffer.alloc(10), passphrase)).toThrow('too short');
  });

  it('should handle large payloads', () => {
    const largePlaintext = 'x'.repeat(100_000);
    const encrypted = encrypt(largePlaintext, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe(largePlaintext);
  });

  it('should handle unicode content', () => {
    const plaintext = '日本語テスト 🎉 émojis and spëcial chars: < > & " \'';
    const encrypted = encrypt(plaintext, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe(plaintext);
  });

  // Verify 1MB payload encrypts/decrypts correctly — exercises buffer handling
  // for realistic token cache sizes (large MSAL caches with many accounts)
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

  // Binary-like data: ensure random byte content survives the UTF-8 roundtrip
  // when the plaintext is a base64-encoded binary blob
  it('should handle binary-like data via base64 encoding', () => {
    const binaryData = randomBytes(1024);
    const base64Str = binaryData.toString('base64');
    const encrypted = encrypt(base64Str, passphrase);
    const decrypted = decrypt(encrypted, passphrase);
    expect(decrypted).toBe(base64Str);
    expect(Buffer.from(decrypted, 'base64')).toEqual(binaryData);
  });

  // Wrong passphrase must throw — not silently return garbage.
  // GCM's auth tag ensures integrity: wrong key → authentication failure.
  it('should throw a descriptive error with wrong passphrase', () => {
    const plaintext = 'sensitive credentials';
    const encrypted = encrypt(plaintext, passphrase);
    expect(() => decrypt(encrypted, 'completely-wrong-passphrase')).toThrow('Decryption failed');
  });

  // Corrupted ciphertext must throw — verifies GCM integrity protection.
  // Flipping bits in the ciphertext portion should trigger auth tag mismatch.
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

  // Encrypt the same text twice → different ciphertext each time.
  // This validates that fresh random salt and IV are used per call,
  // which is critical for GCM security (IV reuse breaks confidentiality).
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

describe('getPassphrase', () => {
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
