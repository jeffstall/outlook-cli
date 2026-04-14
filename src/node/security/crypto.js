/**
 * AES-256-GCM encryption for token cache files.
 *
 * Binary format (stored as a single Buffer):
 *   [salt: 32 bytes] [iv: 12 bytes] [authTag: 16 bytes] [ciphertext: variable]
 *
 * Key derivation: PBKDF2 with SHA-512, 310,000 iterations (OWASP 2023 recommendation).
 * Each encrypt() call generates a fresh random salt and IV, so identical plaintext
 * produces different ciphertext every time.
 *
 * GCM's authentication tag (authTag) provides integrity — if any byte of the
 * encrypted file is modified, decryption will fail with "Unsupported state or
 * unable to authenticate data" rather than silently returning garbage.
 */
import { randomBytes, createCipheriv, createDecipheriv, pbkdf2Sync } from 'crypto';
import { hostname, userInfo } from 'os';

const ALGORITHM = 'aes-256-gcm';
const IV_LENGTH = 12;       // 96-bit IV for GCM (NIST SP 800-38D recommended, .NET compatible)
const SALT_LENGTH = 32;     // 256-bit salt for PBKDF2
const TAG_LENGTH = 16;      // 128-bit GCM authentication tag
const KEY_LENGTH = 32;      // 256-bit key for AES-256
const PBKDF2_ITERATIONS = 310_000; // OWASP 2023 recommended minimum
const PBKDF2_DIGEST = 'sha512';

/**
 * Derive an AES-256 key from a passphrase and salt using PBKDF2.
 * The high iteration count makes brute-force attacks impractical even
 * if the encrypted cache file is stolen.
 */
function deriveKey(passphrase, salt) {
  return pbkdf2Sync(passphrase, salt, PBKDF2_ITERATIONS, KEY_LENGTH, PBKDF2_DIGEST);
}

/**
 * Encrypt plaintext with AES-256-GCM.
 *
 * @param {string} plaintext - UTF-8 string to encrypt (typically serialized MSAL cache JSON)
 * @param {string} passphrase - Passphrase for key derivation
 * @returns {Buffer} Binary blob: salt(32) + iv(16) + authTag(16) + ciphertext
 */
export function encrypt(plaintext, passphrase) {
  if (!passphrase || typeof passphrase !== 'string') {
    throw new Error('Passphrase is required for encryption');
  }

  // Fresh random salt and IV for every encrypt call — critical for security.
  // Reusing salt+IV with the same key would compromise GCM confidentiality.
  const salt = randomBytes(SALT_LENGTH);
  const iv = randomBytes(IV_LENGTH);
  const key = deriveKey(passphrase, salt);

  const cipher = createCipheriv(ALGORITHM, key, iv);
  const encrypted = Buffer.concat([
    cipher.update(Buffer.from(plaintext, 'utf-8')),
    cipher.final(),
  ]);
  const tag = cipher.getAuthTag();

  // Pack everything into a single buffer for file storage.
  // Order matters — decrypt() reads bytes at fixed offsets.
  return Buffer.concat([salt, iv, tag, encrypted]);
}

/**
 * Decrypt data encrypted by encrypt().
 *
 * @param {Buffer|string} data - Encrypted blob (Buffer or base64 string)
 * @param {string} passphrase - Same passphrase used for encryption
 * @returns {string} Decrypted UTF-8 plaintext
 * @throws {Error} If passphrase is wrong or data was tampered with
 */
export function decrypt(data, passphrase) {
  if (!passphrase || typeof passphrase !== 'string') {
    throw new Error('Passphrase is required for decryption');
  }

  if (!Buffer.isBuffer(data)) {
    data = Buffer.from(data, 'base64');
  }

  // Validate minimum size: must have at least salt + iv + tag
  const minLength = SALT_LENGTH + IV_LENGTH + TAG_LENGTH;
  if (data.length < minLength) {
    throw new Error('Invalid encrypted data: too short');
  }

  // Try current 12-byte IV format first, fall back to legacy 16-byte IV format
  // for caches encrypted before the IV size was standardized to NIST 96-bit.
  try {
    return decryptWithIvLength(data, passphrase, IV_LENGTH);
  } catch {
    const LEGACY_IV_LENGTH = 16;
    if (data.length >= SALT_LENGTH + LEGACY_IV_LENGTH + TAG_LENGTH) {
      return decryptWithIvLength(data, passphrase, LEGACY_IV_LENGTH);
    }
    throw new Error('Decryption failed: invalid passphrase or tampered data');
  }
}

function decryptWithIvLength(data, passphrase, ivLength) {
  const salt = data.subarray(0, SALT_LENGTH);
  const iv = data.subarray(SALT_LENGTH, SALT_LENGTH + ivLength);
  const tag = data.subarray(SALT_LENGTH + ivLength, SALT_LENGTH + ivLength + TAG_LENGTH);
  const ciphertext = data.subarray(SALT_LENGTH + ivLength + TAG_LENGTH);

  const key = deriveKey(passphrase, salt);
  const decipher = createDecipheriv(ALGORITHM, key, iv);
  decipher.setAuthTag(tag);

  try {
    const decrypted = Buffer.concat([
      decipher.update(ciphertext),
      decipher.final(),
    ]);
    return decrypted.toString('utf-8');
  } catch (err) {
    throw new Error('Decryption failed: invalid passphrase or tampered data');
  }
}

/**
 * Get the passphrase for encrypting a specific account's token cache.
 *
 * Priority:
 *   1. OUTLOOK_CLI_PASSPHRASE env var — use this in CI/shared environments
 *   2. Machine-derived string — zero-config convenience for personal machines
 *
 * The machine-derived passphrase ties the cache to a specific user + machine + account.
 * If you copy the cache file to another machine, it won't decrypt (by design).
 *
 * @param {string} accountAlias - Account name, included in the derivation to prevent
 *   cross-account decryption if someone copies cache files between accounts
 */
export function getPassphrase(accountAlias = 'default') {
  if (process.env.OUTLOOK_CLI_PASSPHRASE) {
    return process.env.OUTLOOK_CLI_PASSPHRASE;
  }

  // Machine-derived passphrase — unique per user/machine/account combination.
  // Not cryptographically strong, but sufficient for at-rest encryption
  // where the attacker already has local access.
  const host = hostname();
  const user = userInfo().username;
  return `outlook-cli:${user}@${host}:${accountAlias}`;
}
