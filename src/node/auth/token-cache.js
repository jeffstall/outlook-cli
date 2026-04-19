/**
 * Encrypted token cache plugin for MSAL.
 *
 * MSAL uses a plugin interface (ICachePlugin) with two hooks:
 *   - beforeCacheAccess: called BEFORE any token operation → decrypt from disk
 *   - afterCacheAccess:  called AFTER any token operation  → encrypt to disk
 *
 * Each account gets its own file: ~/.outlook-cli/cache-<alias>.enc
 * The file contains: salt(32) + iv(16) + authTag(16) + ciphertext (AES-256-GCM)
 *
 * The passphrase is derived from either:
 *   1. OUTLOOK_CLI_PASSPHRASE env var (recommended for shared/CI environments)
 *   2. Machine-derived string: username + hostname + account alias (zero-config default)
 *
 * This is NOT a general-purpose key-value cache — it stores the serialized
 * MSAL token cache which includes access tokens, refresh tokens, and account metadata.
 */
import { readFileSync, writeFileSync, existsSync, chmodSync, mkdirSync, statSync, renameSync, unlinkSync } from 'fs';
import { join, dirname } from 'path';
import { platform } from 'os';
import { randomBytes } from 'crypto';
import { encrypt, decrypt, getPassphrase } from '../security/crypto.js';
import { getAccountManager } from '../accounts/manager.js';

/**
 * Set restrictive file permissions on Unix systems (no-op on Windows).
 * Cache files contain encrypted tokens — restrict to owner read/write only.
 */
function setRestrictivePermissions(filePath) {
  if (platform() === 'win32') return;
  try {
    chmodSync(filePath, 0o600);
  } catch {
    // Best-effort: don't crash if chmod fails (e.g., unsupported filesystem)
  }
}

/**
 * Ensure the config directory has restrictive permissions on Unix.
 */
function ensureDirectoryPermissions(dirPath) {
  if (platform() === 'win32') return;
  try {
    if (existsSync(dirPath)) {
      chmodSync(dirPath, 0o700);
    }
  } catch {
    // Best-effort
  }
}

/**
 * Create an MSAL-compatible cache plugin for a specific account.
 *
 * @param {string} accountAlias - Account nickname, used to derive file path and passphrase
 * @returns {object} MSAL ICachePlugin with beforeCacheAccess and afterCacheAccess hooks
 */
export function createCachePlugin(accountAlias) {
  const manager = getAccountManager();
  const configDir = manager.getConfigDir();
  const cacheFile = join(configDir, `cache-${accountAlias}.enc`);
  const passphrase = getPassphrase(accountAlias);

  // Ensure config directory has restrictive permissions (Unix only)
  ensureDirectoryPermissions(configDir);

  // Track decryption failures so getToken() can surface the real cause
  // instead of a misleading "no valid token" message.
  let lastDecryptError = null;

  return {
    // MSAL calls this before reading/writing any tokens.
    // We decrypt the on-disk cache and deserialize it into MSAL's in-memory cache.
    beforeCacheAccess: async (cacheContext) => {
      if (existsSync(cacheFile)) {
        try {
          const encryptedData = readFileSync(cacheFile);
          const decrypted = decrypt(encryptedData, passphrase);
          cacheContext.tokenCache.deserialize(decrypted);
          lastDecryptError = null;
        } catch (err) {
          // Decryption failure = wrong passphrase, corrupt file, or file from
          // a different machine (machine-derived passphrase won't match).
          // Starting fresh means the user must re-authenticate, but it's safer
          // than crashing or using stale tokens.
          lastDecryptError = err;
          console.error(`Warning: Could not decrypt token cache for "${accountAlias}": ${err.message}`);
          console.error('Starting with empty cache. You will need to re-authenticate.');
          console.error(`Fix: Run \`outlook-cli auth login --account ${accountAlias}\` to re-authenticate.`);
        }
      }
    },

    // MSAL calls this after any token operation that changed the cache
    // (new access token, refreshed token, etc.).
    // We serialize MSAL's in-memory cache and encrypt it to disk.
    afterCacheAccess: async (cacheContext) => {
      if (cacheContext.cacheHasChanged) {
        const serialized = cacheContext.tokenCache.serialize();
        const encryptedData = encrypt(serialized, passphrase);
        // Atomic write: write to a unique temp file then rename to prevent
        // corruption when multiple CLI processes access the cache concurrently.
        const tmpFile = cacheFile + `.tmp.${process.pid}.${randomBytes(4).toString('hex')}`;
        writeFileSync(tmpFile, encryptedData);
        try {
          renameSync(tmpFile, cacheFile);
        } catch {
          // Rename can fail on Windows if another process holds a handle.
          // Fall back to direct write — better than losing the cache entirely.
          writeFileSync(cacheFile, encryptedData);
          try { unlinkSync(tmpFile); } catch { /* ignore */ }
        }
        setRestrictivePermissions(cacheFile);
      }
    },

    /** Check if the last cache access had a decryption error. */
    getLastDecryptError() {
      return lastDecryptError;
    },
  };
}
