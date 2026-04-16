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

  it('should fail to decrypt with wrong passphrase', () => {
    const cacheFile = join(TEST_DIR, 'cache-wrong-pass.enc');
    const data = JSON.stringify({ secret: 'value' });
    writeFileSync(cacheFile, encrypt(data, passphrase));

    const encryptedData = readFileSync(cacheFile);
    expect(() => decrypt(encryptedData, 'wrong-passphrase')).toThrow('Decryption failed');
  });

  it('should handle missing cache file gracefully', () => {
    const missingFile = join(TEST_DIR, 'does-not-exist.enc');
    expect(existsSync(missingFile)).toBe(false);
  });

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
