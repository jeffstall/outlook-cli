/**
 * Configurable permission system for outlook-cli.
 *
 * Replaces hardcoded FORBIDDEN_SCOPES with a user-configurable permission
 * system in accounts.json. Supports a `defaults` block, parent inheritance
 * chains, +/- permission modifiers, and send_to whitelist.
 *
 * Resolution algorithm:
 * 1. Start with `defaults` block (all fields)
 * 2. If account has `parent`, recursively resolve parent first
 * 3. Overlay account's own fields — scalars replace; permissions use +/- merge
 * 4. Circular parent references → error
 * 5. `send_to` whitelist is inherited via union (children can add, not remove)
 */

/**
 * Merge a modifier list into a base list using +/- prefixes.
 * Items with `+` prefix are added; items with `-` prefix are removed.
 * Items without a prefix replace the list entirely (only at defaults level).
 *
 * @param {string[]} base - Current accumulated list
 * @param {string[]} modifiers - New items, possibly with +/- prefixes
 * @param {boolean} isDefaults - Whether this is the defaults level (no prefix = literal)
 * @returns {string[]} Merged list
 */
function mergeWithModifiers(base, modifiers, isDefaults = false) {
  if (!modifiers || modifiers.length === 0) {
    return [...base];
  }

  // At defaults level, items without +/- are used as-is (literal values)
  if (isDefaults) {
    return modifiers.map(m => m.replace(/^[+-]/, ''));
  }

  // Check if ALL items have modifiers — if none have +/-, treat as full replacement
  const hasModifiers = modifiers.some(m => m.startsWith('+') || m.startsWith('-'));
  if (!hasModifiers) {
    return [...modifiers];
  }

  const result = [...base];
  for (const item of modifiers) {
    if (item.startsWith('+')) {
      const scope = item.slice(1);
      if (!result.some(r => r.localeCompare(scope, undefined, { sensitivity: 'accent' }) === 0)) {
        result.push(scope);
      }
    } else if (item.startsWith('-')) {
      const scope = item.slice(1);
      const idx = result.findIndex(r => r.localeCompare(scope, undefined, { sensitivity: 'accent' }) === 0);
      if (idx !== -1) {
        result.splice(idx, 1);
      }
    } else {
      // No modifier in a mixed list — add if not present
      if (!result.some(r => r.localeCompare(item, undefined, { sensitivity: 'accent' }) === 0)) {
        result.push(item);
      }
    }
  }
  return result;
}

/**
 * Merge send_to arrays via case-insensitive union.
 * Children can add recipients but not remove parent restrictions.
 *
 * @param {string[]} base - Current accumulated send_to list
 * @param {string[]} additions - New addresses to union
 * @returns {string[]} Merged list (case-insensitive unique)
 */
function mergeSendTo(base, additions) {
  if (!additions || additions.length === 0) {
    return [...base];
  }
  const result = [...base];
  for (const addr of additions) {
    if (!result.some(r => r.localeCompare(addr, undefined, { sensitivity: 'accent' }) === 0)) {
      result.push(addr);
    }
  }
  return result;
}

/**
 * Internal recursive resolver with circular-reference detection.
 *
 * @param {string} alias - Account alias to resolve
 * @param {object} accountsData - Full accounts.json data
 * @param {Set<string>} visited - Aliases already in the resolution chain
 * @returns {{ allowed: string[], forbidden: string[], send_to: string[] }}
 */
function resolveRecursive(alias, accountsData, visited) {
  if (visited.has(alias)) {
    throw new Error(
      `Circular parent reference detected: ${[...visited, alias].join(' → ')}`
    );
  }
  visited.add(alias);

  const accounts = accountsData.accounts || {};
  const account = accounts[alias];
  if (!account) {
    throw new Error(`Account '${alias}' not found in accounts data`);
  }

  // Start with defaults
  const defaults = accountsData.defaults?.permissions || {};
  let allowed = mergeWithModifiers([], defaults.allowed || [], true);
  let forbidden = mergeWithModifiers([], defaults.forbidden || [], true);
  let sendTo = [...(defaults.send_to || [])];

  // If account has a parent, resolve parent first
  if (account.parent) {
    const parentResult = resolveRecursive(account.parent, accountsData, visited);
    allowed = parentResult.allowed;
    forbidden = parentResult.forbidden;
    sendTo = parentResult.send_to;
  }

  // Overlay account's own permissions
  const perms = account.permissions || {};
  if (perms.allowed) {
    allowed = mergeWithModifiers(allowed, perms.allowed);
  }
  if (perms.forbidden) {
    forbidden = mergeWithModifiers(forbidden, perms.forbidden);
  }
  if (perms.send_to) {
    sendTo = mergeSendTo(sendTo, perms.send_to);
  }

  return { allowed, forbidden, send_to: sendTo };
}

/**
 * Resolve the effective permissions for an account by walking the
 * defaults → parent chain → account overlay.
 *
 * @param {string} accountAlias - The account alias to resolve
 * @param {object} accountsData - Full accounts.json data
 * @returns {{ allowed: string[], forbidden: string[], send_to: string[] }}
 */
export function resolvePermissions(accountAlias, accountsData) {
  return resolveRecursive(accountAlias, accountsData, new Set());
}

/**
 * Validate that all recipients are in the send_to whitelist.
 * If send_to is empty or undefined, all recipients are allowed.
 *
 * @param {string[]} recipients - Array of recipient email addresses
 * @param {{ send_to: string[] }} resolvedPermissions - Resolved permissions
 * @returns {true} Always returns true if valid
 * @throws {Error} If any recipients are not whitelisted
 */
export function validateRecipients(recipients, resolvedPermissions) {
  const whitelist = resolvedPermissions?.send_to;
  if (!whitelist || whitelist.length === 0) {
    return true;
  }

  const blocked = recipients.filter(
    r => !whitelist.some(w => w.localeCompare(r, undefined, { sensitivity: 'accent' }) === 0)
  );

  if (blocked.length > 0) {
    throw new Error(
      `Recipients not in send_to whitelist: ${blocked.join(', ')}`
    );
  }

  return true;
}

/**
 * Get the forbidden scopes from resolved permissions.
 *
 * @param {{ forbidden: string[] }} resolvedPermissions
 * @returns {string[]}
 */
export function getForbiddenScopes(resolvedPermissions) {
  return resolvedPermissions?.forbidden || [];
}

/**
 * Get the allowed scopes from resolved permissions.
 *
 * @param {{ allowed: string[] }} resolvedPermissions
 * @returns {string[]}
 */
export function getAllowedScopes(resolvedPermissions) {
  return resolvedPermissions?.allowed || [];
}
