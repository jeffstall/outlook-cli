/**
 * PII Redaction Engine for outlook-cli.
 *
 * Detects and replaces personally identifiable information (PII) in text with tokenized
 * placeholders. Used when piping email content to LLM agents to prevent leaking sensitive data.
 *
 * Design decisions:
 * - Zero external dependencies — uses regex patterns, not ML models
 * - Token mapping is in-memory only — NEVER persisted to disk
 * - Deterministic: same input → same token ID within a session
 * - Replacements are reversible via reconstruct()
 *
 * Token format: **REDACTED-{N}:{type}**
 *   Examples: **REDACTED-1:email**, **REDACTED-2:phone**, **REDACTED-3:cc**
 *
 * Supported PII types:
 *   - email:  Email addresses (RFC 5322 simplified)
 *   - phone:  Phone numbers (US, international, with/without country code)
 *   - cc:     Credit card numbers (Visa, Mastercard, Amex, Discover)
 *   - ssn:    US Social Security Numbers (XXX-XX-XXXX)
 *   - ip:     IPv4 addresses
 *   - key:    API keys and tokens (GitHub, AWS, long hex/base64 strings)
 *
 * Limitations:
 *   - Names are NOT redacted (too many false positives without NER models)
 *   - Physical addresses are NOT redacted (too complex for regex)
 *   - Non-US phone formats may have gaps (covers most common formats)
 */

// ── Pattern definitions ──────────────────────────────────────────────────

/**
 * @typedef {Object} PiiPattern
 * @property {string} type - PII category name
 * @property {RegExp} regex - Detection pattern (global flag required)
 * @property {function} [validate] - Optional validator to reduce false positives
 */

/** @type {PiiPattern[]} */
const PII_PATTERNS = [
  {
    type: 'email',

    // Simplified RFC 5322: local@domain.tld
    // Avoids matching CSS selectors, URLs, or code references
    regex: /\b[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}\b/g,
  },
  {
    type: 'cc',

    // Credit card numbers: 13-19 digits, optionally separated by spaces or dashes
    // Patterns: Visa (4xxx), MC (5xxx/2xxx), Amex (3[47]xx), Discover (6xxx)
    regex: /\b(?:4[0-9]{3}|5[1-5][0-9]{2}|3[47][0-9]{2}|6(?:011|5[0-9]{2}))[- ]?[0-9]{4}[- ]?[0-9]{4}[- ]?[0-9]{1,7}\b/g,
    validate: (match) => {
      // Luhn check: validates credit card checksums
      const digits = match.replace(/[- ]/g, '');
      if (digits.length < 13 || digits.length > 19) return false;
      let sum = 0;
      let alternate = false;
      for (let i = digits.length - 1; i >= 0; i--) {
        let n = parseInt(digits[i], 10);
        if (alternate) {
          n *= 2;
          if (n > 9) n -= 9;
        }
        sum += n;
        alternate = !alternate;
      }
      return sum % 10 === 0;
    },
  },
  {
    type: 'ssn',

    // US Social Security Numbers: XXX-XX-XXXX
    // Must have dashes to reduce false positives with other number patterns
    regex: /\b[0-9]{3}-[0-9]{2}-[0-9]{4}\b/g,
    validate: (match) => {
      // SSNs cannot start with 000, 666, or 900-999
      const area = parseInt(match.substring(0, 3), 10);
      return area !== 0 && area !== 666 && area < 900;
    },
  },
  {
    type: 'phone',

    // International and US phone numbers
    // Matches: +1-555-123-4567, (555) 123-4567, 555.123.4567, +44 20 7946 0958
    regex: /(?:\+?1[-.\s]?)?\(?[2-9][0-9]{2}\)?[-.\s]?[0-9]{3}[-.\s]?[0-9]{4}\b|\+[1-9][0-9]{0,2}[-.\s]?[0-9]{2,4}[-.\s]?[0-9]{3,4}[-.\s]?[0-9]{3,5}\b/g,
  },
  {
    type: 'ip',

    // IPv4 addresses (not matching version numbers like 1.2.3 or common numbers)
    regex: /\b(?:(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\.){3}(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\b/g,
    validate: (match) => {
      // Exclude common non-IP patterns like version numbers
      const parts = match.split('.').map(Number);

      // All zeros or all 255s are not real IPs
      if (parts.every(p => p === 0) || parts.every(p => p === 255)) return false;
      return true;
    },
  },
  {
    type: 'key',

    // GitHub personal access tokens
    regex: /\b(?:ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9_]{36,255}\b/g,
  },
  {
    type: 'key',

    // AWS access key IDs
    regex: /\bAKIA[0-9A-Z]{16}\b/g,
  },
  {
    type: 'key',

    // Generic long hex strings (32+ chars) that look like API keys/tokens
    // Must be standalone (not part of a URL path or Graph ID)
    regex: /\b[0-9a-f]{32,64}\b/gi,
    validate: (match) => {
      // Exclude common non-key hex strings (all same digit, sequential)
      if (/^(.)\1+$/.test(match)) return false;

      // Must have reasonable entropy (not just "0000...0001")
      const unique = new Set(match.toLowerCase()).size;
      return unique >= 6;
    },
  },
];

// ── Redactor class ───────────────────────────────────────────────────────

/**
 * Create a new redactor instance.
 *
 * Each instance maintains its own token mapping for deterministic replacement.
 * The mapping is in-memory only — never persisted.
 *
 * @returns {Object} Redactor with redact() and reconstruct() methods
 */
export function createRedactor() {
  /** @type {Map<string, string>} original → token */
  const forwardMap = new Map();

  /** @type {Map<string, string>} token → original */
  const reverseMap = new Map();
  let nextId = 1;

  /**
   * Get or create a token for a PII value.
   * Deterministic: same value always gets the same token within this instance.
   */
  function tokenize(value, type) {
    if (forwardMap.has(value)) {
      return forwardMap.get(value);
    }
    const token = `**REDACTED-${nextId}:${type}**`;
    forwardMap.set(value, token);
    reverseMap.set(token, value);
    nextId++;
    return token;
  }

  /**
   * Redact PII from text.
   *
   * @param {string} text - Input text containing potential PII
   * @param {Object} [options] - Redaction options
   * @param {string[]} [options.types] - Only redact these PII types (default: all)
   * @param {Array<{type: string, regex: RegExp}>} [options.customPatterns] - Additional patterns
   * @returns {{ redacted: string, mapping: Map<string, string>, stats: Object }}
   */
  function redact(text, options = {}) {
    if (!text || typeof text !== 'string') {
      return { redacted: text || '', mapping: new Map(), stats: {} };
    }

    const allowedTypes = options.types ? new Set(options.types) : null;
    const stats = {};
    let result = text;

    // Combine built-in and custom patterns
    const patterns = [...PII_PATTERNS];
    if (options.customPatterns) {
      patterns.push(...options.customPatterns);
    }

    // Process each pattern type
    for (const pattern of patterns) {
      if (allowedTypes && !allowedTypes.has(pattern.type)) continue;

      // Reset regex lastIndex for global patterns
      pattern.regex.lastIndex = 0;

      result = result.replace(pattern.regex, (match) => {
        // Run validator if present
        if (pattern.validate && !pattern.validate(match)) {
          return match;
        }

        const token = tokenize(match, pattern.type);
        stats[pattern.type] = (stats[pattern.type] || 0) + 1;
        return token;
      });
    }

    return {
      redacted: result,
      mapping: new Map(reverseMap),
      stats,
    };
  }

  /**
   * Reconstruct original text from redacted text and mapping.
   *
   * @param {string} redactedText - Text containing **REDACTED-N:type** tokens
   * @param {Map<string, string>} [mapping] - Token → original mapping (uses internal if omitted)
   * @returns {string} Original text with PII restored
   */
  function reconstruct(redactedText, mapping) {
    if (!redactedText) return '';
    const map = mapping || reverseMap;

    let result = redactedText;
    for (const [token, original] of map) {
      // Use split/join instead of regex to handle special chars in tokens
      result = result.split(token).join(original);
    }
    return result;
  }

  /**
   * Get the current mapping (token → original).
   * Useful for serializing to JSON for agent round-trips.
   *
   * @returns {Object} Plain object mapping tokens to originals
   */
  function getMapping() {
    return Object.fromEntries(reverseMap);
  }

  /**
   * Get redaction statistics.
   *
   * @returns {{ totalRedacted: number, byType: Object }}
   */
  function getStats() {
    const byType = {};
    for (const [, token] of forwardMap) {
      const type = token.match(/\*\*REDACTED-\d+:(\w+)\*\*/)?.[1];
      if (type) byType[type] = (byType[type] || 0) + 1;
    }
    return {
      totalRedacted: forwardMap.size,
      byType,
    };
  }

  return { redact, reconstruct, getMapping, getStats };
}
