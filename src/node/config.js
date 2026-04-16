/**
 * Config loading — resolves settings from multiple sources.
 *
 * CONFIG RESOLUTION ORDER (last wins):
 *   1. Hardcoded defaults (tenantId: "common", logLevel: "warn")
 *   2. Environment variables (OUTLOOK_CLI_CLIENT_ID, etc.)
 *   3. Config file (~/.outlook-cli/config.json) — OVERRIDES env vars
 *
 * IMPORTANT: The config file wins over env vars via Object.assign. This is
 * intentional — the config file is the user's persistent preference, while env
 * vars may be set globally for other tools. If you need env vars to win, don't
 * set the same key in config.json.
 *
 * NOTE: Per-account settings (clientId, tenantId) in accounts.json take
 * precedence over these global defaults. This config is only used as a fallback
 * when no account-specific value is set.
 *
 * C# PORT NOTE: Use IConfiguration with layered providers (appsettings.json,
 * environment variables, command-line args) for the same pattern.
 */

import { readFileSync, existsSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';

const CONFIG_DIR = join(homedir(), '.outlook-cli');

/**
 * Load configuration from environment variables and config file.
 */
export function loadConfig() {
  // Step 1: Start with defaults, overlaid with environment variables
  const config = {
    clientId: process.env.OUTLOOK_CLI_CLIENT_ID || null,
    tenantId: process.env.OUTLOOK_CLI_TENANT_ID || 'common',
    passphrase: process.env.OUTLOOK_CLI_PASSPHRASE || null,
    logLevel: process.env.OUTLOOK_CLI_LOG_LEVEL || 'warn',
  };

  // Step 2: Overlay with config file (wins over env vars)
  const configFile = join(CONFIG_DIR, 'config.json');
  if (existsSync(configFile)) {
    try {
      const fileConfig = JSON.parse(readFileSync(configFile, 'utf-8'));
      Object.assign(config, fileConfig);
    } catch {
      // Invalid config file — use defaults
    }
  }

  return config;
}
