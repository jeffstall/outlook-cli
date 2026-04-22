/**
 * Rule evaluation engine for the watch system.
 *
 * Evaluates a set of rules against incoming mail or calendar change events.
 * Each rule has conditions (all must match — AND logic) and actions to execute
 * when matched. Empty conditions always match (catch-all rule).
 *
 * MAIL CONDITIONS (all optional, case-insensitive matching):
 *   from               — exact email address match
 *   from_contains      — substring match on sender address
 *   subject_contains   — substring match on subject line
 *   has_attachments    — boolean (true/false)
 *   is_read            — boolean
 *   importance         — "low" | "normal" | "high"
 *
 * CALENDAR CONDITIONS:
 *   subject_contains          — substring match
 *   is_cancelled              — boolean
 *   starts_within_minutes     — event starts within N minutes from now
 */

/**
 * Evaluate all rules against a change event and return matched rules.
 *
 * @param {object} event - The Graph API event/message object
 * @param {string} resourceType - "mail" or "calendar"
 * @param {Array<{ id: string, conditions: object, actions: Array }>} rules - Rules to evaluate
 * @returns {Array<{ id: string, conditions: object, actions: Array }>} Matched rules
 */
export function evaluateRules(event, resourceType, rules) {
  if (!Array.isArray(rules) || rules.length === 0) {
    return [];
  }

  return rules.filter(rule => matchesConditions(event, resourceType, rule.conditions));
}

/**
 * Check whether an event matches all conditions in a rule.
 *
 * All conditions must match (AND logic). Empty conditions = always match.
 *
 * @param {object} event - The Graph API event/message object
 * @param {string} resourceType - "mail" or "calendar"
 * @param {object} conditions - Condition key-value pairs
 * @returns {boolean} True if all conditions match
 */
export function matchesConditions(event, resourceType, conditions) {
  if (!conditions || typeof conditions !== 'object') return true;

  const keys = Object.keys(conditions);
  if (keys.length === 0) return true;

  for (const key of keys) {
    const expected = conditions[key];

    if (resourceType === 'mail') {
      if (!matchMailCondition(event, key, expected)) return false;
    } else if (resourceType === 'calendar') {
      if (!matchCalendarCondition(event, key, expected)) return false;
    }
  }

  return true;
}

/**
 * Match a single mail condition against an event.
 *
 * @param {object} event - Mail message object from Graph API
 * @param {string} key - Condition key
 * @param {*} expected - Expected value
 * @returns {boolean} Whether this condition matches
 */
function matchMailCondition(event, key, expected) {
  switch (key) {
    case 'from': {
      const fromAddr = event.from?.emailAddress?.address || '';
      return fromAddr.toLowerCase() === String(expected).toLowerCase();
    }
    case 'from_contains': {
      const fromAddr = event.from?.emailAddress?.address || '';
      return fromAddr.toLowerCase().includes(String(expected).toLowerCase());
    }
    case 'subject_contains': {
      const subject = event.subject || '';
      return subject.toLowerCase().includes(String(expected).toLowerCase());
    }
    case 'has_attachments':
      return event.hasAttachments === expected;
    case 'is_read':
      return event.isRead === expected;
    case 'importance':
      return (event.importance || '').toLowerCase() === String(expected).toLowerCase();
    default:

      // Unknown condition — ignore (don't fail)
      return true;
  }
}

/**
 * Match a single calendar condition against an event.
 *
 * @param {object} event - Calendar event object from Graph API
 * @param {string} key - Condition key
 * @param {*} expected - Expected value
 * @returns {boolean} Whether this condition matches
 */
function matchCalendarCondition(event, key, expected) {
  switch (key) {
    case 'subject_contains': {
      const subject = event.subject || '';
      return subject.toLowerCase().includes(String(expected).toLowerCase());
    }
    case 'is_cancelled':
      return event.isCancelled === expected;
    case 'starts_within_minutes': {
      if (!event.start?.dateTime) return false;
      const startTime = new Date(event.start.dateTime).getTime();
      const now = Date.now();
      const diffMinutes = (startTime - now) / 60000;
      return diffMinutes >= 0 && diffMinutes <= expected;
    }
    default:
      return true;
  }
}
