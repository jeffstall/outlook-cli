/**
 * JSON input file loading and CLI option merging.
 *
 * This module supports a powerful input pattern: users can provide options via
 * CLI flags, a JSON file (--input), or piped stdin (--input -). All three
 * sources are merged with a clear precedence order:
 *
 *   CLI flags  >  JSON file  >  defaults
 *
 * This means CLI flags always win. Only explicitly-provided CLI values (not
 * undefined) override JSON values, so omitting a CLI flag lets the JSON value
 * through. This enables scripted workflows where a JSON template provides
 * defaults and CLI flags provide overrides.
 *
 * C# PORT NOTE: Commander.js sets omitted options to undefined. In C#, use
 * nullable types and check HasValue to distinguish "not provided" from "provided".
 */

import { readFileSync } from 'fs';

/**
 * Load JSON input from a file or stdin ("-").
 * Returns the parsed object, or an empty object if no input file specified.
 */
export async function loadInput(filePath) {
  if (!filePath) return {};

  let raw;
  if (filePath === '-') {
    raw = await readStdin();
  } else {
    raw = readFileSync(filePath, 'utf-8');
  }

  try {
    return JSON.parse(raw);
  } catch (err) {
    throw new Error(`Invalid JSON in input file "${filePath}": ${err.message}`);
  }
}

/**
 * Read all of stdin as a string.
 *
 * STDIN PIPE DETECTION: process.stdin.isTTY is true when the user is typing
 * interactively (no pipe). When true, we resolve immediately with "{}" so the
 * CLI doesn't hang waiting for input that will never come. When false (piped),
 * we read until EOF. This is the standard Node.js pattern for detecting pipes.
 *
 * C# PORT NOTE: Use Console.IsInputRedirected in .NET for the same check.
 */
function readStdin() {
  return new Promise((resolve, reject) => {
    const chunks = [];
    process.stdin.setEncoding('utf-8');
    process.stdin.on('data', (chunk) => chunks.push(chunk));
    process.stdin.on('end', () => resolve(chunks.join('')));
    process.stdin.on('error', reject);

    // If stdin is a TTY (no pipe), resolve immediately with empty JSON
    // to avoid blocking the CLI waiting for interactive input.
    if (process.stdin.isTTY) {
      resolve('{}');
    }
  });
}

/**
 * Merge CLI options with JSON input.
 *
 * PRECEDENCE: CLI options take precedence over JSON values. Only non-undefined
 * CLI values override — this lets users omit flags to fall through to JSON defaults.
 *
 * Order: start with JSON as base → overlay explicitly-set CLI values.
 */
export function mergeInput(jsonInput, cliOptions) {
  const merged = { ...jsonInput };
  for (const [key, value] of Object.entries(cliOptions)) {
    if (value !== undefined) {
      merged[key] = value;
    }
  }
  return merged;
}

/**
 * Resolve body content: supports inline string, file path, or bodyFile in JSON.
 * Returns { contentType: "Text"|"HTML", content: "..." }
 *
 * BODY FILE AUTO-DETECTION: When a bodyFile is specified and no explicit
 * bodyContentType is set, the file extension determines the content type.
 * Files ending in .html or .htm are treated as HTML; everything else is Text.
 * This lets users do `--body-file message.html` without also specifying
 * `--body-content-type HTML`.
 *
 * Priority: bodyFile > body (inline string) > empty
 */
export async function resolveBody(options) {
  let content = '';
  let contentType = options.bodyContentType || 'Text';

  if (options.bodyFile) {
    const { readFile } = await import('fs/promises');
    content = await readFile(options.bodyFile, 'utf-8');
    // Auto-detect HTML from file extension if not explicitly set
    if (!options.bodyContentType && (options.bodyFile.endsWith('.html') || options.bodyFile.endsWith('.htm'))) {
      contentType = 'HTML';
    }
    // Auto-detect markdown template from .md extension.
    // When a .md file is used as body-file, convert it to email-safe HTML.
    // Template variables from --template-vars or templateVars in JSON input
    // are substituted before conversion. This enables rich email composition
    // from simple markdown files without manual HTML authoring.
    if (!options.bodyContentType && options.bodyFile.endsWith('.md')) {
      const { processTemplate } = await import('./output/template.js');
      const result = processTemplate(content, options.templateVars || {});
      content = result.content;
      contentType = result.contentType;
    }
  } else if (options.body) {
    content = options.body;
  }

  return { contentType, content };
}
