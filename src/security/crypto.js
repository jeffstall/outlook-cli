import { randomBytes, createCipheriv, createDecipheriv, pbkdf2Sync } from 'crypto';
import { hostname, userInfo } from 'os';

const ALGORITHM = 'aes-256-gcm';
const IV_LENGTH = 16;
const SALT_LENGTH = 32;
const TAG_LENGTH = 16;
const KEY_LENGTH = 32;
const PBKDF2_ITERATIONS = 310_000;
const PBKDF2_DIGEST = 'sha512';

/**
 * Derive an AES-256 key from a passphrase using PBKDF2.
 */
function deriveKey(passphrase, salt) {
  return pbkdf2Sync(passphrase, salt, PBKDF2_ITERATIONS, KEY_LENGTH, PBKDF2_DIGEST);
}

/**
 * Encrypt plaintext with AES-256-GCM.
 * Returns a Buffer containing: salt (32) + iv (16) + authTag (16) + ciphertext.
 */
export function encrypt(plaintext, passphrase) {
  if (!passphrase || typeof passphrase !== 'string') {
    throw new Error('Passphrase is required for encryption');
  }

  const salt = randomBytes(SALT_LENGTH);
  const iv = randomBytes(IV_LENGTH);
  const key = deriveKey(passphrase, salt);

  const cipher = createCipheriv(ALGORITHM, key, iv);
  const encrypted = Buffer.concat([
    cipher.update(Buffer.from(plaintext, 'utf-8')),
    cipher.final(),
  ]);
  const tag = cipher.getAuthTag();

  // Format: salt + iv + tag + ciphertext
  return Buffer.concat([salt, iv, tag, encrypted]);
}

/**
 * Decrypt ciphertext encrypted with encrypt().
 * Returns the plaintext string.
 */
export function decrypt(data, passphrase) {
  if (!passphrase || typeof passphrase !== 'string') {
    throw new Error('Passphrase is required for decryption');
  }

  if (!Buffer.isBuffer(data)) {
    data = Buffer.from(data, 'base64');
  }

  const minLength = SALT_LENGTH + IV_LENGTH + TAG_LENGTH;
  if (data.length < minLength) {
    throw new Error('Invalid encrypted data: too short');
  }

  const salt = data.subarray(0, SALT_LENGTH);
  const iv = data.subarray(SALT_LENGTH, SALT_LENGTH + IV_LENGTH);
  const tag = data.subarray(SALT_LENGTH + IV_LENGTH, SALT_LENGTH + IV_LENGTH + TAG_LENGTH);
  const ciphertext = data.subarray(SALT_LENGTH + IV_LENGTH + TAG_LENGTH);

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
 * Get a passphrase for token encryption.
 * Priority: OUTLOOK_CLI_PASSPHRASE env var > machine-derived passphrase.
 */
export function getPassphrase(accountAlias = 'default') {
  if (process.env.OUTLOOK_CLI_PASSPHRASE) {
    return process.env.OUTLOOK_CLI_PASSPHRASE;
  }

  // Machine-derived passphrase (convenience for personal machines)
  const host = hostname();
  const user = userInfo().username;
  return `outlook-cli:${user}@${host}:${accountAlias}`;
}
