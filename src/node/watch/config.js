/**
 * Watch config loader and validator.
 *
 * Loads a JSON config file that defines multiple watch jobs, each with
 * its own account, resource type, schedule, and rule set. The config
 * drives the WatchManager for multi-job orchestration.
 *
 * Config schema:
 * {
 *   "watches": [{
 *     "id": string (required, unique),
 *     "account": string (required),
 *     "resource": "mail" | "calendar" (required),
 *     "folder": string (optional, default "Inbox" for mail),
 *     "schedule": string (required — see schedule.js),
 *     "rules": [{
 *       "id": string,
 *       "conditions": { from?, from_contains?, subject_contains?, ... },
 *       "actions": [{ type: "move"|"mark-read"|"flag"|"run"|"channel", ... }]
 *     }]
 *   }]
 * }
 */

import { readFileSync } from 'fs';
import { parseSchedule } from './schedule.js';

const VALID_RESOURCES = ['mail', 'calendar'];
const VALID_ACTION_TYPES = ['move', 'mark-read', 'flag', 'unflag', 'run', 'channel'];

/**
 * Load and validate a watch config JSON file.
 *
 * @param {string} filePath - Path to the JSON config file
 * @returns {object} Parsed and validated config
 * @throws {Error} If the file can't be read or the config is invalid
 */
export function loadWatchConfig(filePath) {
  let raw;
  try {
    raw = readFileSync(filePath, 'utf-8');
  } catch (err) {
    throw new Error(`Cannot read watch config: ${filePath} — ${err.message}`);
  }

  let config;
  try {
    config = JSON.parse(raw);
  } catch (err) {
    throw new Error(`Invalid JSON in watch config: ${filePath} — ${err.message}`);
  }

  return validateWatchConfig(config);
}

/**
 * Validate and normalize a watch config object.
 *
 * @param {object} config - Raw config object
 * @returns {object} Normalized config with defaults applied
 * @throws {Error} If any required field is missing or invalid
 */
export function validateWatchConfig(config) {
  if (!config || typeof config !== 'object') {
    throw new Error('Watch config must be a JSON object');
  }

  if (!Array.isArray(config.watches) || config.watches.length === 0) {
    throw new Error('Watch config must have a non-empty "watches" array');
  }

  const seenIds = new Set();
  const normalized = {
    watches: config.watches.map((watch, index) => validateWatch(watch, index, seenIds)),
  };

  return normalized;
}

/**
 * Validate a single watch entry.
 *
 * @param {object} watch - Raw watch config entry
 * @param {number} index - Position in the watches array (for error messages)
 * @param {Set<string>} seenIds - Set of previously seen IDs (for uniqueness check)
 * @returns {object} Normalized watch entry
 */
function validateWatch(watch, index, seenIds) {
  if (!watch || typeof watch !== 'object') {
    throw new Error(`watches[${index}]: must be an object`);
  }

  // Required: id
  if (!watch.id || typeof watch.id !== 'string') {
    throw new Error(`watches[${index}]: "id" is required and must be a string`);
  }
  if (seenIds.has(watch.id)) {
    throw new Error(`watches[${index}]: duplicate id "${watch.id}"`);
  }
  seenIds.add(watch.id);

  // Required: account
  if (!watch.account || typeof watch.account !== 'string') {
    throw new Error(`watches[${index}]: "account" is required and must be a string`);
  }

  // Required: resource
  if (!VALID_RESOURCES.includes(watch.resource)) {
    throw new Error(`watches[${index}]: "resource" must be one of: ${VALID_RESOURCES.join(', ')}`);
  }

  // Required: schedule
  if (!watch.schedule || typeof watch.schedule !== 'string') {
    throw new Error(`watches[${index}]: "schedule" is required and must be a string`);
  }

  // Validate schedule string parses correctly
  parseSchedule(watch.schedule);

  // Optional: folder (defaults to Inbox for mail)
  const folder = watch.folder || (watch.resource === 'mail' ? 'Inbox' : undefined);

  // Optional: rules (defaults to empty array)
  const rules = Array.isArray(watch.rules)
    ? watch.rules.map((rule, rIdx) => validateRule(rule, index, rIdx))
    : [];

  return {
    id: watch.id,
    account: watch.account,
    resource: watch.resource,
    folder,
    schedule: watch.schedule,
    rules,
  };
}

/**
 * Validate a single rule within a watch entry.
 *
 * @param {object} rule - Raw rule object
 * @param {number} watchIdx - Parent watch index
 * @param {number} ruleIdx - Rule index within the watch
 * @returns {object} Validated rule
 */
function validateRule(rule, watchIdx, ruleIdx) {
  if (!rule || typeof rule !== 'object') {
    throw new Error(`watches[${watchIdx}].rules[${ruleIdx}]: must be an object`);
  }

  const id = rule.id || `rule-${watchIdx}-${ruleIdx}`;
  const conditions = rule.conditions || {};
  const actions = Array.isArray(rule.actions) ? rule.actions : [];

  // Validate each action has a valid type
  for (let i = 0; i < actions.length; i++) {
    const action = actions[i];
    if (!action || typeof action !== 'object' || !VALID_ACTION_TYPES.includes(action.type)) {
      throw new Error(
        `watches[${watchIdx}].rules[${ruleIdx}].actions[${i}]: ` +
        `"type" must be one of: ${VALID_ACTION_TYPES.join(', ')}`
      );
    }
  }

  return { id, conditions, actions };
}
