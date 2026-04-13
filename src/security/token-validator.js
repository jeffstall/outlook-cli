/**
 * JWT scope validator — defense-in-depth against Mail.Send.
 * Decodes the JWT payload (no signature verification needed since
 * we're checking our own token's claims, not authenticating someone else).
 */

const FORBIDDEN_SCOPES = ['Mail.Send', 'Mail.Send.Shared', 'Mail.ReadWrite.All'];

/**
 * Decode a JWT payload without verifying the signature.
 */
export function decodeJwtPayload(token) {
  if (!token || typeof token !== 'string') {
    throw new Error('Invalid token: must be a non-empty string');
  }

  const parts = token.split('.');
  if (parts.length !== 3) {
    throw new Error('Invalid JWT format: expected 3 parts');
  }

  try {
    const payload = Buffer.from(parts[1], 'base64url').toString('utf-8');
    return JSON.parse(payload);
  } catch (err) {
    throw new Error(`Failed to decode JWT payload: ${err.message}`);
  }
}

/**
 * Check if a token contains any forbidden scopes.
 * Returns { valid: true } or { valid: false, forbidden: [...] }.
 */
export function checkScopes(token) {
  const payload = decodeJwtPayload(token);
  const scp = payload.scp || '';
  const scopes = typeof scp === 'string' ? scp.split(' ') : [];

  const forbidden = scopes.filter(s => FORBIDDEN_SCOPES.includes(s));

  if (forbidden.length > 0) {
    return { valid: false, forbidden, scopes };
  }

  return { valid: true, scopes };
}

/**
 * Validate token scopes — throws if any forbidden scopes are present.
 */
export function validateTokenScopes(token) {
  const result = checkScopes(token);
  if (!result.valid) {
    throw new Error(
      `SECURITY: Token contains forbidden scope(s): ${result.forbidden.join(', ')}. ` +
      'This application must not have Mail.Send permission. ' +
      'Please re-register the Azure app without Mail.Send.'
    );
  }
  return result;
}
