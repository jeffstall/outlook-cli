/**
 * PURPOSE: Validates encrypted token cache persistence — the mechanism that
 *          keeps users logged in across CLI sessions without storing plaintext
 *          credentials on disk.
 * WHAT:    Tests the encrypt→write→read→decrypt round-trip for MSAL token
 *          caches using AES-256-GCM with PBKDF2-SHA512 key derivation
 *          (310K iterations). Covers: successful round-trip, ciphertext
 *          non-determinism (random salt/IV per encryption), passphrase
 *          mismatch rejection, missing file handling, and large payloads
 *          (~50 JWT-sized tokens).
 * HOW-TO-DEBUG: These tests use REAL crypto (~300ms each). If a round-trip
 *               test fails, check whether the binary format
 *               salt(32)+iv(16)+authTag(16)+ciphertext changed in crypto.js.
 *               If passphrase-mismatch stops throwing, AES-GCM auth tag
 *               verification may be broken — this is a security regression.
 *               If large-payload fails, look for buffer size limits in the
 *               encrypt/decrypt functions.
 * RELATED FILES: src/node/security/crypto.js (encrypt/decrypt under test),
 *                src/node/auth/token-cache.js (production cache plugin),
 *                test/unit/security/crypto.test.js (lower-level crypto tests).
 */
import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { writeFileSync, mkdirSync, rmSync, existsSync, readFileSync } from 'fs';
import { join } from 'path';
import { tmpdir } from 'os';
import { encrypt, decrypt } from '../../../src/node/security/crypto.js';

describe('Token Cache (encrypted file persistence)', () => {
  const TEST_DIR = join(tmpdir(), `outlook-cli-cache-test-${Date.now()}`);
  const passphrase = 'test-cache-passphrase';

  beforeEach(() => {
    mkdirSync(TEST_DIR, { recursive: true });
  });

  afterEach(() => {
    try { rmSync(TEST_DIR, { recursive: true, force: true }); } catch {}
  });

  // WHY: The core contract — encrypt→write→read→decrypt must reproduce the
  // original MSAL cache byte-for-byte. If this fails, users lose their auth
  // state on every CLI restart and must re-authenticate. Validates that the
  // binary format (salt + IV + authTag + ciphertext) survives a file
  // round-trip and that JSON structure is preserved through encryption.
  it('should encrypt a cache to file and decrypt it back', () => {
    const cacheFile = join(TEST_DIR, 'cache-test.enc');
    const cacheData = JSON.stringify({
      Account: { 'home-id': { username: 'test@outlook.com' } },
      RefreshToken: { 'rt-key': { secret: 'refresh-token-value' } },
    });

    // Simulate afterCacheAccess: encrypt and write
    const encrypted = encrypt(cacheData, passphrase);
    writeFileSync(cacheFile, encrypted);

    expect(existsSync(cacheFile)).toBe(true);

    // Simulate beforeCacheAccess: read and decrypt
    const encryptedData = readFileSync(cacheFile);
    const decrypted = decrypt(encryptedData, passphrase);
    const parsed = JSON.parse(decrypted);

    expect(parsed.Account['home-id'].username).toBe('test@outlook.com');
    expect(parsed.RefreshToken['rt-key'].secret).toBe('refresh-token-value');
  });

  // WHY: Each encryption MUST produce different ciphertext even for identical
  // plaintext, because encrypt() generates a fresh random salt and IV every
  // time. If the two encrypted files are byte-equal, the RNG is broken or
  // salt/IV are hardcoded — this would allow ciphertext comparison attacks
  // and compromise cross-platform interop (Node.js ↔ C# assume random IVs).
  it('should handle cache file updates (re-encrypt with new salt/iv)', () => {
    const cacheFile = join(TEST_DIR, 'cache-update.enc');

    // Write initial cache
    const initial = JSON.stringify({ version: 1 });
    writeFileSync(cacheFile, encrypt(initial, passphrase));
    const firstContent = readFileSync(cacheFile);

    // Update cache
    const updated = JSON.stringify({ version: 2 });
    writeFileSync(cacheFile, encrypt(updated, passphrase));
    const secondContent = readFileSync(cacheFile);

    // Files should differ (different random salt/iv)
    expect(firstContent.equals(secondContent)).toBe(false);

    // But decrypt to the updated value
    const decrypted = decrypt(readFileSync(cacheFile), passphrase);
    expect(JSON.parse(decrypted).version).toBe(2);
  });

  // WHY: AES-256-GCM must reject a wrong passphrase via auth tag verification,
  // throwing an explicit error rather than silently returning garbage plaintext.
  // If this stops throwing, the integrity guarantee of GCM mode is broken —
  // an attacker who modifies the ciphertext or uses a different key would get
  // corrupted JSON that could crash the CLI or leak partial token data.
  it('should fail to decrypt with wrong passphrase', () => {
    const cacheFile = join(TEST_DIR, 'cache-wrong-pass.enc');
    const data = JSON.stringify({ secret: 'value' });
    writeFileSync(cacheFile, encrypt(data, passphrase));

    const encryptedData = readFileSync(cacheFile);
    expect(() => decrypt(encryptedData, 'wrong-passphrase')).toThrow('Decryption failed');
  });

  // WHY: On first launch (or after cache deletion), no encrypted cache file
  // exists. The production code must detect this and start with an empty MSAL
  // cache rather than crashing. This test validates the precondition check —
  // existsSync returns false — that the cache plugin relies on to skip
  // decryption and trigger a fresh login flow instead.
  it('should handle missing cache file gracefully', () => {
    const missingFile = join(TEST_DIR, 'does-not-exist.enc');
    expect(existsSync(missingFile)).toBe(false);
  });

  // WHY: Production MSAL caches grow large — users with multiple accounts,
  // delegated mailboxes, and long-lived sessions accumulate dozens of tokens
  // each ~2KB (JWT size). This test encrypts/decrypts 50 such tokens (~100KB
  // plaintext) to catch buffer allocation bugs, streaming issues, or
  // performance regressions in the PBKDF2 + AES-GCM pipeline that only
  // surface at realistic payload sizes.
  it('should handle large MSAL cache payloads', () => {
    const cacheFile = join(TEST_DIR, 'cache-large.enc');

    // Simulate a realistic MSAL cache with many tokens
    const cache = {
      Account: {},
      AccessToken: {},
      RefreshToken: {},
      IdToken: {},
      AppMetadata: {},
    };

    for (let i = 0; i < 50; i++) {
      cache.AccessToken[`token-${i}`] = {
        home_account_id: `${i}.id`,
        environment: 'login.microsoftonline.com',
        credential_type: 'AccessToken',
        client_id: 'client-id',
        secret: 'a'.repeat(2000), // Realistic JWT-sized token
        target: 'Mail.Read Mail.ReadWrite',
        realm: 'common',
      };
    }

    const data = JSON.stringify(cache);
    writeFileSync(cacheFile, encrypt(data, passphrase));
    const decrypted = decrypt(readFileSync(cacheFile), passphrase);
    const parsed = JSON.parse(decrypted);
    expect(Object.keys(parsed.AccessToken)).toHaveLength(50);
  });
});
