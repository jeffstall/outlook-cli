import { readFileSync, existsSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';

const CONFIG_DIR = join(homedir(), '.outlook-cli');

/**
 * Load configuration from environment variables and config file.
 */
export function loadConfig() {
  const config = {
    clientId: process.env.OUTLOOK_CLI_CLIENT_ID || null,
    tenantId: process.env.OUTLOOK_CLI_TENANT_ID || 'common',
    passphrase: process.env.OUTLOOK_CLI_PASSPHRASE || null,
    logLevel: process.env.OUTLOOK_CLI_LOG_LEVEL || 'warn',
  };

  // Load from config file if it exists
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
