/**
 * Action executor for the watch rules engine.
 *
 * When a rule matches an incoming change event, its actions are executed
 * sequentially. If any action fails, remaining actions for that rule are
 * skipped (fail-fast per rule).
 *
 * BUILT-IN ACTIONS:
 *   move       — move message to a folder (mail only)
 *   mark-read  — mark message as read (mail only)
 *   flag       — flag message (mail only)
 *   unflag     — remove flag from message (mail only)
 *   run        — execute a shell command with template substitution
 *   channel    — reserved for future webhook/channel integration
 *
 * TEMPLATE SUBSTITUTION:
 *   The "run" action supports {{varname}} placeholders that are replaced
 *   with values from the event data. Missing variables → empty string.
 *   Values are shell-escaped to prevent command injection.
 */

import { exec } from 'child_process';

const RUN_TIMEOUT_MS = 30000;

/**
 * Execute matched rule actions sequentially.
 *
 * @param {Array<{ type: string, [key: string]: any }>} actions - Actions to execute
 * @param {object} eventData - Normalized event data for template vars
 * @param {object} context - Execution context
 * @param {object} context.client - GraphClient for API calls
 * @param {string} context.resourceType - "mail" or "calendar"
 * @param {Function} [context.log] - Logging function (defaults to console.log)
 */
export async function executeActions(actions, eventData, context) {
  const log = context.log || console.log;

  for (const action of actions) {
    try {
      await executeSingleAction(action, eventData, context);
    } catch (err) {
      log(`Action "${action.type}" failed: ${err.message}`);
      break; // Stop remaining actions for this rule
    }
  }
}

/**
 * Execute a single action.
 *
 * @param {object} action - Action definition
 * @param {object} eventData - Event data for template substitution
 * @param {object} context - Execution context with client and resourceType
 */
async function executeSingleAction(action, eventData, context) {
  const { client } = context;

  switch (action.type) {
    case 'move': {
      if (!action.folder) throw new Error('move action requires "folder" property');
      const { moveMessage } = await import('../graph/mail.js');
      await moveMessage(client, eventData.message_id, action.folder);
      break;
    }
    case 'mark-read': {
      const { markRead } = await import('../graph/mail.js');
      await markRead(client, eventData.message_id, true);
      break;
    }
    case 'flag': {
      const { flagMessage } = await import('../graph/mail.js');
      await flagMessage(client, eventData.message_id, true);
      break;
    }
    case 'unflag': {
      const { flagMessage } = await import('../graph/mail.js');
      await flagMessage(client, eventData.message_id, false);
      break;
    }
    case 'run': {
      if (!action.command) throw new Error('run action requires "command" property');
      const command = substituteTemplateVars(action.command, eventData);
      await runCommand(command, action.timeout || RUN_TIMEOUT_MS);
      break;
    }
    case 'channel':

      // Reserved for future webhook/channel integration
      break;
    default:
      throw new Error(`Unknown action type: "${action.type}"`);
  }
}

/**
 * Substitute {{varname}} template placeholders with event data values.
 *
 * Missing variables are replaced with empty strings. Values are shell-escaped
 * to prevent command injection when used in "run" actions.
 *
 * Available template variables:
 *   Mail: message_id, from, to, cc, subject, body_preview, importance, received_date
 *   Calendar: event_id, subject, start, end, location, organizer
 *
 * @param {string} template - Template string with {{varname}} placeholders
 * @param {object} eventData - Key-value map of available variables
 * @returns {string} Template with placeholders replaced
 */
export function substituteTemplateVars(template, eventData) {
  return template.replace(/\{\{(\w+)\}\}/g, (match, varName) => {
    const value = eventData[varName];
    if (value === undefined || value === null) return '';
    return shellEscape(String(value));
  });
}

/**
 * Escape a string for safe shell usage.
 *
 * Wraps the value in single quotes and escapes any single quotes within.
 * This prevents command injection via user-controlled mail content.
 *
 * @param {string} str - Raw string value
 * @returns {string} Shell-safe escaped string
 */
export function shellEscape(str) {
  // Replace single quotes with '\'' (end quote, escaped quote, start quote)
  return "'" + str.replace(/'/g, "'\\''") + "'";
}

/**
 * Execute a shell command with timeout.
 *
 * @param {string} command - Shell command to execute
 * @param {number} timeout - Timeout in milliseconds
 * @returns {Promise<{ stdout: string, stderr: string }>}
 */
function runCommand(command, timeout) {
  return new Promise((resolve, reject) => {
    exec(command, { timeout }, (error, stdout, stderr) => {
      if (error) {
        reject(new Error(`Command failed: ${error.message}`));
        return;
      }
      resolve({ stdout, stderr });
    });
  });
}

/**
 * Normalize a Graph API mail message into template variable data.
 *
 * @param {object} msg - Graph API message object
 * @returns {object} Flat key-value map of template variables
 */
export function normalizeMailEventData(msg) {
  return {
    message_id: msg.id || '',
    from: msg.from?.emailAddress?.address || '',
    to: (msg.toRecipients || []).map(r => r.emailAddress?.address).join(', '),
    cc: (msg.ccRecipients || []).map(r => r.emailAddress?.address).join(', '),
    subject: msg.subject || '',
    body_preview: msg.bodyPreview || '',
    importance: msg.importance || 'normal',
    received_date: msg.receivedDateTime || '',
  };
}

/**
 * Normalize a Graph API calendar event into template variable data.
 *
 * @param {object} evt - Graph API calendar event object
 * @returns {object} Flat key-value map of template variables
 */
export function normalizeCalendarEventData(evt) {
  return {
    event_id: evt.id || '',
    subject: evt.subject || '',
    start: evt.start?.dateTime || '',
    end: evt.end?.dateTime || '',
    location: evt.location?.displayName || '',
    organizer: evt.organizer?.emailAddress?.address || '',
  };
}
