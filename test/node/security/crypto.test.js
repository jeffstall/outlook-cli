import { describe, it, expect } from 'vitest';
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
