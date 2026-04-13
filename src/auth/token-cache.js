import { readFileSync, writeFileSync, existsSync } from 'fs';
import { join } from 'path';
import { encrypt, decrypt, getPassphrase } from '../security/crypto.js';
import { getAccountManager } from '../accounts/manager.js';

/**
 * MSAL ICachePlugin implementation that encrypts the token cache at rest.
 * Each account gets its own cache file: ~/.outlook-cli/cache-<alias>.enc
 */
export function createCachePlugin(accountAlias) {
  const manager = getAccountManager();
  const cacheFile = join(manager.getConfigDir(), `cache-${accountAlias}.enc`);
  const passphrase = getPassphrase(accountAlias);

  return {
    beforeCacheAccess: async (cacheContext) => {
      if (existsSync(cacheFile)) {
        try {
          const encryptedData = readFileSync(cacheFile);
          const decrypted = decrypt(encryptedData, passphrase);
          cacheContext.tokenCache.deserialize(decrypted);
        } catch (err) {
          // If decryption fails (wrong passphrase, corrupt file), start fresh
          console.error(`Warning: Could not decrypt token cache for "${accountAlias}": ${err.message}`);
          console.error('Starting with empty cache. You may need to re-authenticate.');
        }
      }
    },

    afterCacheAccess: async (cacheContext) => {
      if (cacheContext.cacheHasChanged) {
        const serialized = cacheContext.tokenCache.serialize();
        const encryptedData = encrypt(serialized, passphrase);
        writeFileSync(cacheFile, encryptedData);
      }
    },
  };
}
