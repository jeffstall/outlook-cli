/**
 * JWT scope validator — defense-in-depth against Mail.Send.
 * Decodes the JWT payload (no signature verification needed since
 * we're checking our own token's claims, not authenticating someone else).
 *
 * For personal Microsoft accounts, access tokens are opaque (not JWT).
 * In that case, use validateGrantedScopes() with the MSAL response's
 * scopes array instead.
 */

// Mail.Send (direct send from own account) remains forbidden.
// Mail.Send.Shared is allowed — it only permits delegate send-on-behalf-of.
const FORBIDDEN_SCOPES = ['Mail.Send', 'Mail.ReadWrite.All'];

/**
 * Decode a JWT payload without verifying the signature.
 * Returns null if the token is not a valid JWT (e.g., opaque token).
 */
export function decodeJwtPayload(token) {
  if (!token || typeof token !== 'string') {
    return null;
  }

  const parts = token.split('.');
  if (parts.length !== 3) {
    return null; // opaque token — not a JWT
  }

  try {
    const payload = Buffer.from(parts[1], 'base64url').toString('utf-8');
    return JSON.parse(payload);
  } catch {
    return null;
  }
}

/**
 * Check if a set of scope strings contains any forbidden scopes.
 */
function findForbiddenScopes(scopes) {
  return scopes.filter(s =>
    FORBIDDEN_SCOPES.some(f => s.localeCompare(f, undefined, { sensitivity: 'accent' }) === 0)
  );
}

/**
 * Check if a token contains any forbidden scopes.
 * Returns { valid: true } or { valid: false, forbidden: [...] }.
 * Returns { valid: true, opaque: true } if the token is not a JWT.
 */
export function checkScopes(token) {
  const payload = decodeJwtPayload(token);
  if (!payload) {
    return { valid: true, opaque: true, scopes: [] };
  }

  const scp = payload.scp || '';
  const scopes = typeof scp === 'string' ? scp.split(' ') : [];
  const forbidden = findForbiddenScopes(scopes);

  if (forbidden.length > 0) {
    return { valid: false, forbidden, scopes };
  }

  return { valid: true, scopes };
}

/**
 * Validate token scopes — throws if any forbidden scopes are present.
 * Accepts either a JWT token string or an MSAL AuthenticationResult.
 */
export function validateTokenScopes(tokenOrResult) {
  // If given an MSAL result object with a scopes array, check that
  if (tokenOrResult && typeof tokenOrResult === 'object' && Array.isArray(tokenOrResult.scopes)) {
    const forbidden = findForbiddenScopes(tokenOrResult.scopes);
    if (forbidden.length > 0) {
      throw new Error(
        `SECURITY: Token contains forbidden scope(s): ${forbidden.join(', ')}. ` +
        'This application must not have Mail.Send permission. ' +
        'Please re-register the Azure app without Mail.Send.'
      );
    }
    // Also check the access token if it's a JWT
    if (tokenOrResult.accessToken) {
      const jwtResult = checkScopes(tokenOrResult.accessToken);
      if (!jwtResult.valid) {
        throw new Error(
          `SECURITY: Token contains forbidden scope(s): ${jwtResult.forbidden.join(', ')}. ` +
          'This application must not have Mail.Send permission. ' +
          'Please re-register the Azure app without Mail.Send.'
        );
      }
    }
    return { valid: true, scopes: tokenOrResult.scopes };
  }

  // Legacy path: raw token string
  const result = checkScopes(tokenOrResult);
  if (!result.valid) {
    throw new Error(
      `SECURITY: Token contains forbidden scope(s): ${result.forbidden.join(', ')}. ` +
      'This application must not have Mail.Send permission. ' +
      'Please re-register the Azure app without Mail.Send.'
    );
  }
  return result;
}
