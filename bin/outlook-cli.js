#!/usr/bin/env node

/**
 * Entry point for the outlook-cli tool.
 *
 * This file is intentionally minimal — all logic lives in src/.
 * Commander.js parses process.argv and dispatches to the appropriate
 * subcommand handler (auth, account, mail, calendar, contacts).
 */

import { createProgram } from '../src/node/cli/index.js';
import { stampVersion } from '../src/node/version.js';

stampVersion();
const program = createProgram();
program.parse(process.argv);
