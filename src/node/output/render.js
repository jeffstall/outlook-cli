/**
 * Output render dispatcher — selects format and writes to file or stdout.
 *
 * FORMAT SELECTION: The user controls output format via:
 *   --format <text|json|markdown|md|html>  (explicit format)
 *   --json                                  (shorthand for --format json)
 *   default: text
 *
 * FILE OUTPUT: When --output <file> is specified, rendered content is written to the file instead
 * of stdout. This enables `outlook-cli mail inbox --format html --output inbox.html` for
 * generating reports.
 *
 * ENTITY TYPE DISPATCH: Each renderer module (formatter.js, markdown.js, html.js) exports
 * functions named after entity types (mailList, mailDetail, etc.). The render() function looks
 * up the function by name on the selected renderer module. If the entity type doesn't exist on
 * the renderer, it falls back to `generic`.
 *
 * C# PORT NOTE: This maps to a Strategy pattern — IOutputRenderer with implementations for each
 * format, selected at runtime.
 */

import * as text from './formatter.js';
import * as markdown from './markdown.js';
import * as html from './html.js';

// "md" is an alias for "markdown" so users can use either name
const renderers = { text, markdown, md: markdown, html };

/**
 * Render data into a string for the given entity type and format.
 *
 * Dispatch logic:
 *   1. "json" format → bypass renderers, use JSON.stringify directly
 *   2. Look up the renderer module by format name (text, markdown, html)
 *   3. Look up the entity-specific function on the renderer (e.g. renderer.mailList)
 *   4. Fall back to generic if entity type function doesn't exist
 *
 * @param {*} data - The data to render
 * @param {string} entityType - One of: mailList, mailDetail, folderList,
 *   eventList, eventDetail, calendarList, contactList, attachmentList, generic
 * @param {string} format - One of: text, json, markdown, md, html
 * @param {*} extra - Extra arg passed to the renderer (e.g., title for eventList)
 * @returns {string}
 */
export function render(data, entityType, format = 'text', extra) {
  // JSON is handled directly — no renderer module needed
  if (format === 'json') {
    return JSON.stringify(data, null, 2);
  }

  const renderer = renderers[format] || renderers.text;
  const fn = renderer[entityType];
  if (!fn) {
    // Unknown entity type — fall back to generic (plain text or JSON dump)
    const genericFn = renderer.generic || text.generic;
    return genericFn(data);
  }
  return fn(data, extra);
}

/**
 * Write rendered content to a file or stdout.
 *
 * When outputFile is specified (--output flag), writes to disk instead of stdout. This enables
 * HTML/Markdown report generation without shell redirection.
 *
 * @param {string} content - The rendered string
 * @param {string} [outputFile] - File path, or undefined for stdout
 */
export async function writeOutput(content, outputFile) {
  if (outputFile) {
    const { writeFile } = await import('fs/promises');
    await writeFile(outputFile, content + '\n', 'utf-8');
  } else {
    process.stdout.write(content + '\n');
  }
}

/**
 * Resolve the output format from global options.
 *
 * Priority: --format flag > --json shorthand > default "text"
 */
export function resolveFormat(globalOpts) {
  if (globalOpts.format) return globalOpts.format;
  if (globalOpts.json) return 'json';
  return 'text';
}

/**
 * All-in-one: render data and write to the appropriate destination.
 *
 * This is the primary output function for CLI commands. It chains:
 *   1. resolveFormat — determine format from global options
 *   2. render — convert data to a formatted string
 *   3. writeOutput — write to file or stdout
 *
 * @param {*} data - The data to render
 * @param {string} entityType - Entity type name
 * @param {object} globalOpts - Program global options (format, json, output)
 * @param {*} [extra] - Extra arg for renderer (e.g., title)
 */
export async function output(data, entityType, globalOpts, extra) {
  const format = resolveFormat(globalOpts);
  const content = render(data, entityType, format, extra);
  await writeOutput(content, globalOpts.output);
}
