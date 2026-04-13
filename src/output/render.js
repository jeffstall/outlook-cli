/**
 * Output render dispatcher — selects format and writes to file or stdout.
 */

import * as text from './formatter.js';
import * as markdown from './markdown.js';
import * as html from './html.js';

const renderers = { text, markdown, md: markdown, html };

/**
 * Render data into a string for the given entity type and format.
 *
 * @param {*} data - The data to render
 * @param {string} entityType - One of: mailList, mailDetail, folderList,
 *   eventList, eventDetail, calendarList, contactList, generic
 * @param {string} format - One of: text, json, markdown, md, html
 * @param {*} extra - Extra arg passed to the renderer (e.g., title for eventList)
 * @returns {string}
 */
export function render(data, entityType, format = 'text', extra) {
  if (format === 'json') {
    return JSON.stringify(data, null, 2);
  }

  const renderer = renderers[format] || renderers.text;
  const fn = renderer[entityType];
  if (!fn) {
    // Fallback: use the generic renderer or JSON
    const genericFn = renderer.generic || text.generic;
    return genericFn(data);
  }
  return fn(data, extra);
}

/**
 * Write rendered content to a file or stdout.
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
 */
export function resolveFormat(globalOpts) {
  if (globalOpts.format) return globalOpts.format;
  if (globalOpts.json) return 'json';
  return 'text';
}

/**
 * All-in-one: render data and write to the appropriate destination.
 * Use this in command actions instead of manual format/output handling.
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
