#!/usr/bin/env node

/**
 * Entry point for the outlook-cli tool.
 *
 * This file is intentionally minimal — all logic lives in src/.
 * Commander.js parses process.argv and dispatches to the appropriate
 * subcommand handler (auth, account, mail, calendar, contacts).
 *
 * Uses parseAsync() so async command errors flow through the global error
 * handler instead of becoming unhandled promise rejections.
 */

import { createProgram } from '../src/node/cli/index.js';
import { stampVersion } from '../src/node/version.js';
import { formatError } from '../src/node/errors.js';

stampVersion();
const program = createProgram();

try {
  await program.parseAsync(process.argv);
} catch (err) {
  // Last-resort handler for errors that escape the command-level error handler.
  // This should rarely fire — the global handler in cli/index.js catches most errors.
  console.error(formatError(err));
  process.exitCode = process.exitCode || 2;
}
