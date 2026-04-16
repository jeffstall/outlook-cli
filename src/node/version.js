/**
 * Version tracking and staleness detection.
 *
 * On every CLI invocation, we write the current version and runtime to
 * ~/.outlook-cli/.last-version.json. If a newer version was previously
 * used, we warn the user that their binary may be out of date.
 */

import { existsSync, readFileSync, writeFileSync, mkdirSync } from 'fs';
import { join } from 'path';
import { homedir } from 'os';
import { createRequire } from 'module';

const require = createRequire(import.meta.url);
const versionInfo = require('../shared/version.json');

const CONFIG_DIR = join(homedir(), '.outlook-cli');
const VERSION_FILE = join(CONFIG_DIR, '.last-version.json');

/**
 * Compare two semver strings. Returns -1, 0, or 1.
 */
export function compareSemver(a, b) {
  const pa = a.split('.').map(Number);
  const pb = b.split('.').map(Number);
  for (let i = 0; i < 3; i++) {
    if ((pa[i] || 0) < (pb[i] || 0)) return -1;
    if ((pa[i] || 0) > (pb[i] || 0)) return 1;
  }
  return 0;
}

/**
 * Check for staleness against the previously-recorded version.
 * Returns an object describing the result:
 *   { stale: boolean, runtimeChanged: boolean, warnings: string[] }
 *
 * Does NOT write to disk — call stampVersion() afterward to record the current run.
 */
export function checkStaleness() {
  const result = { stale: false, runtimeChanged: false, warnings: [] };

  try {
    if (!existsSync(VERSION_FILE)) {
      return result;
    }

    const prev = JSON.parse(readFileSync(VERSION_FILE, 'utf-8'));

    if (prev.version && compareSemver(versionInfo.version, prev.version) < 0) {
      result.stale = true;
      result.warnings.push(
        `Warning: This binary is v${versionInfo.version} but v${prev.version} was used previously. Run 'outlook-cli upgrade' or rebuild.`
      );
    }

    if (prev.runtime && prev.runtime !== 'node') {
      result.runtimeChanged = true;
      result.warnings.push(
        `Note: The last CLI invocation used the "${prev.runtime}" runtime. You are now running "node".`
      );
    }
  } catch {
    // Non-fatal — corrupted file is ignored
  }

  return result;
}

/**
 * Stamp the current version to disk and warn if a newer version was used before.
 * Called on every CLI invocation.
 */
export function stampVersion() {
  try {
    // Check and warn first
    const { warnings } = checkStaleness();
    for (const w of warnings) {
      console.error(w);
    }

    // Write current version
    if (!existsSync(CONFIG_DIR)) {
      mkdirSync(CONFIG_DIR, { recursive: true });
    }
    writeFileSync(VERSION_FILE, JSON.stringify({
      version: versionInfo.version,
      runtime: 'node',
      updatedAt: new Date().toISOString(),
    }, null, 2));
  } catch {
    // Non-fatal — don't block CLI usage if version file is unwritable
  }
}

export { versionInfo };
