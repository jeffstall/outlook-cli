/**
 * Defense-in-depth token scope validator.
 *
 * PURPOSE: Even though we never request Mail.Send in our scope list (msal-client.js),
 * this module validates every token before use to ensure it doesn't contain dangerous
 * scopes. This catches scenarios where:
 *   - The App Registration was misconfigured with admin-granted Mail.Send
 *   - A token was somehow obtained through a different flow
 *   - The MSAL library behavior changes in a future version
 *
 * SCOPE SECURITY MODEL:
 *   FORBIDDEN:
 *     Mail.Send         → Direct send from own account. NEVER allowed.
 *     Mail.ReadWrite.All → Application-level access to ALL mailboxes. NEVER allowed.
 *
 *   ALLOWED (despite sounding dangerous):
 *     Mail.Send.Shared  → Send on behalf of delegate. This is a SEPARATE permission
 *                         from Mail.Send. It only works when the mailbox owner has
 *                         explicitly granted you delegate access in Outlook. Having
 *                         Mail.Send.Shared does NOT let you send as yourself.
 *
 * TOKEN FORMATS:
 *   Work/school accounts → JWT (3-part base64 token with decodable scp claim)
 *   Personal accounts    → Opaque token (not a JWT, cannot be decoded)
 *   For opaque tokens, we validate via the MSAL result's scopes array instead.
 */

// Mail.Send (direct send from own account) remains forbidden.
// Mail.Send.Shared is allowed — it only permits delegate send-on-behalf-of.
const DEFAULT_FORBIDDEN_SCOPES = ['Mail.Send', 'Mail.ReadWrite.All'];

/**
 * Decode a JWT payload without verifying the signature.
 *
 * We don't need signature verification because we're inspecting our OWN token's
 * claims — we're not authenticating someone else. We just want to read the `scp`
 * claim to check for forbidden scopes.
 *
 * @returns {object|null} Parsed payload, or null for opaque (non-JWT) tokens
 */
export function decodeJwtPayload(token) {
  if (!token || typeof token !== 'string') {
    return null;
  }

  // JWTs have exactly 3 parts separated by dots: header.payload.signature
  const parts = token.split('.');
  if (parts.length !== 3) {
    return null; // Opaque token — personal Microsoft accounts return these
  }

  try {
    const payload = Buffer.from(parts[1], 'base64url').toString('utf-8');
    return JSON.parse(payload);
  } catch {
    return null;
  }
}

/**
 * Check if any scopes in the given array are forbidden.
 * Uses case-insensitive comparison (accent-sensitive) because Microsoft
 * may return scopes with different casing.
 *
 * @param {string[]} scopes - Scopes to check
 * @param {string[]} [forbiddenList] - Optional custom forbidden list; defaults to DEFAULT_FORBIDDEN_SCOPES
 */
function findForbiddenScopes(scopes, forbiddenList = DEFAULT_FORBIDDEN_SCOPES) {
  return scopes.filter(s =>
    forbiddenList.some(f => s.localeCompare(f, undefined, { sensitivity: 'accent' }) === 0)
  );
}

/**
 * Check if a raw token string contains any forbidden scopes.
 *
 * @param {string} token - Raw access token string
 * @param {string[]} [forbiddenList] - Optional custom forbidden scopes list
 * @returns {{ valid: boolean, forbidden?: string[], opaque?: boolean, scopes: string[] }}
 */
export function checkScopes(token, forbiddenList) {
  const payload = decodeJwtPayload(token);
  if (!payload) {
    // Opaque token — we can't check scopes from the token itself.
    // The caller should use validateTokenScopes() with the MSAL result instead.
    return { valid: true, opaque: true, scopes: [] };
  }

  // The `scp` claim is a space-separated string of granted scopes
  const scp = payload.scp || '';
  const scopes = typeof scp === 'string' ? scp.split(' ') : [];
  const forbidden = findForbiddenScopes(scopes, forbiddenList);

  if (forbidden.length > 0) {
    return { valid: false, forbidden, scopes };
  }

  return { valid: true, scopes };
}

/**
 * Validate token scopes and throw if any forbidden scopes are present.
 *
 * Called by GraphClient.getToken() on every token acquisition as defense-in-depth.
 * Accepts two input types:
 *   1. MSAL AuthenticationResult object (has .scopes array and .accessToken)
 *   2. Raw JWT token string (legacy path)
 *
 * For MSAL results, we check both the scopes array AND the JWT claims (if decodable).
 * For opaque tokens (personal accounts), the scopes array is the only source of truth.
 *
 * @param {string[]} [forbiddenList] - Optional custom forbidden scopes list; defaults to DEFAULT_FORBIDDEN_SCOPES
 * @throws {Error} If any forbidden scope is detected
 */
export function validateTokenScopes(tokenOrResult, forbiddenList) {
  // Path 1: MSAL result object with a scopes array
  if (tokenOrResult && typeof tokenOrResult === 'object' && Array.isArray(tokenOrResult.scopes)) {
    const forbidden = findForbiddenScopes(tokenOrResult.scopes, forbiddenList);
    if (forbidden.length > 0) {
      throw new Error(
        `SECURITY: Token contains forbidden scope(s): ${forbidden.join(', ')}. ` +
        'This application must not have Mail.Send permission. ' +
        'Please re-register the Azure app without Mail.Send.'
      );
    }
    // Belt-and-suspenders: also decode and check the JWT if possible
    if (tokenOrResult.accessToken) {
      const jwtResult = checkScopes(tokenOrResult.accessToken, forbiddenList);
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

  // Path 2: Raw token string (for backward compatibility / direct use)
  const result = checkScopes(tokenOrResult, forbiddenList);
  if (!result.valid) {
    throw new Error(
      `SECURITY: Token contains forbidden scope(s): ${result.forbidden.join(', ')}. ` +
      'This application must not have Mail.Send permission. ' +
      'Please re-register the Azure app without Mail.Send.'
    );
  }
  return result;
}
