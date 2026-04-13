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
 */
function readStdin() {
  return new Promise((resolve, reject) => {
    const chunks = [];
    process.stdin.setEncoding('utf-8');
    process.stdin.on('data', (chunk) => chunks.push(chunk));
    process.stdin.on('end', () => resolve(chunks.join('')));
    process.stdin.on('error', reject);

    // If stdin is a TTY (no pipe), resolve immediately with empty
    if (process.stdin.isTTY) {
      resolve('{}');
    }
  });
}

/**
 * Merge CLI options with JSON input. CLI options take precedence.
 * Only non-undefined CLI values override JSON values.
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
 */
export async function resolveBody(options) {
  let content = '';
  let contentType = options.bodyContentType || 'Text';

  if (options.bodyFile) {
    const { readFile } = await import('fs/promises');
    content = await readFile(options.bodyFile, 'utf-8');
    // Auto-detect HTML if not explicitly set
    if (!options.bodyContentType && (options.bodyFile.endsWith('.html') || options.bodyFile.endsWith('.htm'))) {
      contentType = 'HTML';
    }
  } else if (options.body) {
    content = options.body;
  }

  return { contentType, content };
}
