/**
 * Markdown-to-HTML email template engine.
 *
 * WHY THIS EXISTS:
 *   Composing HTML emails from the command line is painful — you either write raw
 *   HTML (verbose, error-prone) or send plain text (no formatting). Markdown is
 *   the natural middle ground: easy to write, easy to read, easy to diff. This
 *   module converts markdown templates with {{variable}} substitution into
 *   email-safe HTML.
 *
 * WHY NOT USE AN EXTERNAL LIBRARY:
 *   This project has a zero-dependency philosophy for the CLI itself. A full
 *   markdown parser (marked, markdown-it) would add a dependency tree for a
 *   feature that only needs a subset of markdown. This lightweight converter
 *   handles the constructs that matter for email composition: headings, bold,
 *   italic, links, lists, code blocks, and paragraphs.
 *
 * EMAIL HTML CONSTRAINTS:
 *   Email clients (Outlook, Gmail, Apple Mail) strip <style> blocks and ignore
 *   CSS classes. All styling MUST be inline via style="" attributes. We use a
 *   conservative set of inline styles that render correctly across major clients.
 *
 * CROSS-RUNTIME NOTE:
 *   The C# implementation should produce semantically equivalent HTML for the
 *   same markdown input. Exact whitespace may differ, but the rendered result
 *   should be visually identical.
 *
 * RELATED FILES:
 *   - src/node/input.js (resolveBody detects .md files and calls processTemplate)
 *   - src/node/cli/mail.js (--template-vars CLI option feeds variables here)
 *   - src/node/output/render.js (output dispatch — this module is upstream of it)
 */

// ── HTML ESCAPING ──────────────────────────────────────────────────────
// Escape HTML special characters in user-provided variable values to
// prevent XSS when composing HTML emails. This is critical because
// variable values come from CLI input and could contain malicious HTML.

const HTML_ESCAPE_MAP = {
  '&': '&amp;',
  '<': '&lt;',
  '>': '&gt;',
  '"': '&quot;',
  "'": '&#39;',
};

/**
 * Escape HTML special characters in a string.
 *
 * WHY: Variable values are interpolated into HTML output. Without escaping,
 * a value like `<script>alert('xss')</script>` would inject executable HTML.
 * We escape the 5 characters that have special meaning in HTML.
 */
function escapeHtml(str) {
  return str.replace(/[&<>"']/g, (ch) => HTML_ESCAPE_MAP[ch]);
}

// ── VARIABLE SUBSTITUTION ──────────────────────────────────────────────

/**
 * Substitute {{variable}} placeholders in template text.
 *
 * WHY DOUBLE CURLY BRACES: {{var}} is the de facto standard for template
 * variables (Mustache, Handlebars, Jinja2). It's visually distinct from
 * single braces used in code/JSON, reducing false matches.
 *
 * WHY LEAVE MISSING VARS INTACT: If a variable is referenced but not
 * provided, we leave the {{name}} placeholder as-is rather than erroring
 * or stripping it. This is intentional:
 *   1. Partial substitution is useful (fill some vars now, others later)
 *   2. The user sees exactly which vars they forgot to provide
 *   3. It matches Mustache/Handlebars behavior for missing vars
 *
 * WHY HTML-ESCAPE VALUES: Variable values are user-provided strings that
 * will be embedded in HTML. Escaping prevents XSS and ensures characters
 * like < > & render correctly in the email.
 *
 * @param {string} template - Template text with {{variable}} placeholders
 * @param {Object} templateVars - Map of variable names to values
 * @returns {string} Template with known variables substituted
 */
export function substituteVariables(template, templateVars) {
  if (!templateVars || typeof templateVars !== 'object') return template;

  // Match {{variableName}} — the variable name can contain word characters
  // and dots (for future nested support like {{user.name}}).
  // The regex is intentionally permissive in what it matches but only
  // substitutes keys that exist in templateVars.
  return template.replace(/\{\{([\w.]+)\}\}/g, (match, varName) => {
    if (Object.prototype.hasOwnProperty.call(templateVars, varName)) {
      return escapeHtml(String(templateVars[varName]));
    }
    // Leave unresolved variables as-is so the user can see what's missing
    return match;
  });
}

// ── MARKDOWN TO HTML CONVERSION ────────────────────────────────────────

/**
 * Convert markdown text to email-safe HTML.
 *
 * WHY A CUSTOM CONVERTER: Full markdown parsers (marked, markdown-it) are
 * powerful but add dependencies. For email composition we only need a
 * practical subset: headings, emphasis, links, lists, code, and paragraphs.
 * This converter handles those constructs with targeted regex passes.
 *
 * CONVERSION STRATEGY:
 *   1. Normalize line endings (CRLF → LF)
 *   2. Extract fenced code blocks first (protect them from other passes)
 *   3. Process block-level constructs (headings, HRs, lists)
 *   4. Process inline constructs (bold, italic, links, inline code)
 *   5. Wrap remaining text in paragraphs
 *   6. Restore code blocks
 *   7. Wrap everything in an email-safe HTML shell
 *
 * WHY THIS ORDER: Code blocks must be extracted first because their content
 * should NOT be processed as markdown (e.g., `**not bold**` inside a code
 * block). Block-level constructs are processed before inline ones because
 * headings/lists need line-start anchoring that inline passes would disrupt.
 *
 * @param {string} markdown - Markdown text to convert
 * @returns {string} Email-safe HTML string with inline styles
 */
export function markdownToHtml(markdown) {
  if (!markdown) return wrapEmailHtml('');

  let html = markdown;

  // Normalize line endings — mixed CRLF/LF causes regex anchoring issues
  html = html.replace(/\r\n/g, '\n');

  // ── Step 1: Extract fenced code blocks ──
  // Replace them with placeholders to protect their content from markdown
  // processing. We'll restore them after all other conversions.
  const codeBlocks = [];
  html = html.replace(/```(\w*)\n([\s\S]*?)```/g, (_match, _lang, code) => {
    const idx = codeBlocks.length;
    // Escape HTML inside code blocks so <div> etc. render as text
    codeBlocks.push(escapeHtml(code.replace(/\n$/, '')));
    return `\n%%CODEBLOCK_${idx}%%\n`;
  });

  // ── Step 2: Block-level constructs ──

  // Headings: # through ###### at line start
  // WHY INLINE STYLES: Email clients ignore CSS classes. Each heading gets
  // explicit font-size and margin to render consistently across clients.
  html = html.replace(/^######\s+(.+)$/gm,
    '<h6 style="font-size:11px;margin:12px 0 4px 0;font-family:' +
    'sans-serif;">$1</h6>');
  html = html.replace(/^#####\s+(.+)$/gm,
    '<h5 style="font-size:12px;margin:12px 0 4px 0;font-family:' +
    'sans-serif;">$1</h5>');
  html = html.replace(/^####\s+(.+)$/gm,
    '<h4 style="font-size:14px;margin:14px 0 6px 0;font-family:' +
    'sans-serif;">$1</h4>');
  html = html.replace(/^###\s+(.+)$/gm,
    '<h3 style="font-size:16px;margin:16px 0 6px 0;font-family:' +
    'sans-serif;">$1</h3>');
  html = html.replace(/^##\s+(.+)$/gm,
    '<h2 style="font-size:20px;margin:18px 0 8px 0;font-family:' +
    'sans-serif;">$1</h2>');
  html = html.replace(/^#\s+(.+)$/gm,
    '<h1 style="font-size:24px;margin:20px 0 10px 0;font-family:' +
    'sans-serif;">$1</h1>');

  // Horizontal rules: --- or *** or ___ (3+ chars on their own line)
  html = html.replace(/^[-*_]{3,}\s*$/gm,
    '<hr style="border:none;border-top:1px solid #ccc;margin:20px 0;">');

  // ── Step 3: Lists ──
  // Process lists by finding consecutive list-item lines and wrapping them.
  // Unordered lists: lines starting with - or * (followed by space)
  // Ordered lists: lines starting with digits followed by . and space

  html = processLists(html);

  // ── Step 4: Inline constructs ──
  // Order matters: bold (**) before italic (*) to avoid partial matches.
  // Links before bold/italic to protect URLs containing * characters.

  // Inline code: `code` — process before bold/italic so `**not bold**`
  // inside backticks stays as-is
  html = html.replace(/`([^`]+)`/g,
    '<code style="background:#f4f4f4;padding:2px 6px;border-radius:3px;' +
    'font-family:monospace;font-size:13px;">$1</code>');

  // Links: [text](url) — standard markdown link syntax
  html = html.replace(/\[([^\]]+)\]\(([^)]+)\)/g,
    '<a href="$2" style="color:#0366d6;text-decoration:underline;">$1</a>');

  // Bold: **text** or __text__
  html = html.replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>');
  html = html.replace(/__(.+?)__/g, '<strong>$1</strong>');

  // Italic: *text* or _text_ — use negative lookbehind/ahead to avoid
  // matching inside URLs or already-processed HTML attributes
  html = html.replace(/(?<!\w)\*([^*]+?)\*(?!\w)/g, '<em>$1</em>');
  html = html.replace(/(?<!\w)_([^_]+?)_(?!\w)/g, '<em>$1</em>');

  // ── Step 5: Paragraphs ──
  // Wrap remaining text blocks in <p> tags. A "text block" is one or more
  // consecutive lines that aren't already wrapped in block-level HTML.
  html = wrapParagraphs(html);

  // ── Step 6: Restore code blocks ──
  for (let i = 0; i < codeBlocks.length; i++) {
    html = html.replace(`%%CODEBLOCK_${i}%%`,
      '<pre style="background:#f6f8fa;padding:12px 16px;border-radius:6px;' +
      'overflow-x:auto;font-family:monospace;font-size:13px;line-height:1.5;' +
      'margin:12px 0;"><code>' + codeBlocks[i] + '</code></pre>');
  }

  return wrapEmailHtml(html);
}

/**
 * Process unordered and ordered lists in the markdown text.
 *
 * WHY A SEPARATE FUNCTION: List processing requires stateful tracking of
 * consecutive list-item lines. Doing this inline with simple regex
 * replacements would miss multi-item lists or incorrectly merge separate
 * lists. This function scans line-by-line to group consecutive items.
 *
 * @param {string} text - Partially-processed markdown text
 * @returns {string} Text with list items wrapped in <ul>/<ol> tags
 */
function processLists(text) {
  const lines = text.split('\n');
  const result = [];
  let inUl = false;
  let inOl = false;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];

    // Unordered list item: starts with - or * followed by space
    // WHY NOT JUST *: We check for "* " (with space) to avoid matching
    // horizontal rules (***) or bold markers (**)
    const ulMatch = line.match(/^[\t ]*[-*]\s+(.+)/);
    // Ordered list item: starts with digits, dot, space
    const olMatch = line.match(/^[\t ]*(\d+)\.\s+(.+)/);

    if (ulMatch) {
      if (!inUl) {
        // Close any open ordered list before starting unordered
        if (inOl) { result.push('</ol>'); inOl = false; }
        result.push('<ul style="margin:8px 0;padding-left:24px;">');
        inUl = true;
      }
      result.push(
        `<li style="margin:4px 0;">${ulMatch[1]}</li>`
      );
    } else if (olMatch) {
      if (!inOl) {
        // Close any open unordered list before starting ordered
        if (inUl) { result.push('</ul>'); inUl = false; }
        result.push('<ol style="margin:8px 0;padding-left:24px;">');
        inOl = true;
      }
      result.push(
        `<li style="margin:4px 0;">${olMatch[2]}</li>`
      );
    } else {
      // Non-list line — close any open list
      if (inUl) { result.push('</ul>'); inUl = false; }
      if (inOl) { result.push('</ol>'); inOl = false; }
      result.push(line);
    }
  }

  // Close any list still open at end of input
  if (inUl) result.push('</ul>');
  if (inOl) result.push('</ol>');

  return result.join('\n');
}

/**
 * Wrap remaining non-block text in <p> tags.
 *
 * WHY: After processing headings, lists, HRs, and code blocks, any
 * remaining text lines are plain paragraphs. We group consecutive non-empty,
 * non-block lines into <p> tags. Blank lines separate paragraphs.
 *
 * WHY NOT JUST REPLACE \n\n: Simple double-newline splitting misses
 * single-line paragraphs adjacent to block elements. We need to check
 * whether each line is already a block element before wrapping.
 *
 * @param {string} text - Text with block elements already converted
 * @returns {string} Text with remaining content wrapped in <p> tags
 */
function wrapParagraphs(text) {
  const lines = text.split('\n');
  const result = [];
  let paragraphLines = [];

  // Block-level HTML tags that should NOT be wrapped in <p>
  const blockPattern =
    /^<(h[1-6]|ul|ol|li|pre|hr|blockquote|div|table|%%CODEBLOCK)/i;

  function flushParagraph() {
    if (paragraphLines.length > 0) {
      const content = paragraphLines.join('<br>\n');
      result.push(
        '<p style="margin:8px 0;line-height:1.6;font-family:' +
        'sans-serif;font-size:14px;">' + content + '</p>'
      );
      paragraphLines = [];
    }
  }

  for (const line of lines) {
    const trimmed = line.trim();

    if (trimmed === '') {
      // Blank line — flush current paragraph
      flushParagraph();
    } else if (blockPattern.test(trimmed)) {
      // Already a block element — flush paragraph and pass through
      flushParagraph();
      result.push(line);
    } else {
      // Regular text — accumulate for paragraph wrapping
      paragraphLines.push(trimmed);
    }
  }

  flushParagraph();
  return result.join('\n');
}

/**
 * Wrap HTML content in a minimal email-safe HTML shell.
 *
 * WHY AN HTML SHELL: Email clients need a complete HTML document with
 * proper charset declaration. Without it, special characters may render
 * incorrectly (especially in Outlook). The shell also sets base font
 * styling that applies to all content.
 *
 * WHY THESE SPECIFIC STYLES:
 *   - sans-serif: Most readable on screens, standard for business email
 *   - 14px: Readable on both desktop and mobile without zooming
 *   - #333 color: Softer than pure black, easier on the eyes
 *   - max-width 600px: Standard email width that prevents overly long lines
 *   - margin 0 auto: Centers the content in wide email clients
 *
 * @param {string} bodyHtml - The converted HTML body content
 * @returns {string} Complete HTML document suitable for email
 */
function wrapEmailHtml(bodyHtml) {
  return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
</head>
<body style="margin:0;padding:0;background-color:#ffffff;">
<div style="max-width:600px;margin:0 auto;padding:20px;font-family:sans-serif;font-size:14px;color:#333;line-height:1.6;">
${bodyHtml.trim()}
</div>
</body>
</html>`;
}

// ── FULL PIPELINE ──────────────────────────────────────────────────────

/**
 * Full template pipeline: substitute variables then convert to HTML.
 *
 * WHY A COMBINED FUNCTION: The two steps (substitution → conversion) are
 * almost always used together. This function provides a single entry point
 * that returns the format expected by resolveBody() and the Graph API:
 * { contentType: "HTML", content: "<html>..." }
 *
 * WHY SUBSTITUTE BEFORE CONVERTING: Variables are substituted in the
 * markdown source, not in the HTML output. This means variable values
 * participate in markdown formatting — e.g., **{{name}}** becomes
 * <strong>Jeff</strong>, not <strong>{{name}}</strong>.
 *
 * @param {string} template - Markdown template with {{variable}} placeholders
 * @param {Object} templateVars - Map of variable names to values
 * @returns {{ contentType: string, content: string }} Ready for Graph API
 */
export function processTemplate(template, templateVars) {
  const substituted = substituteVariables(template, templateVars || {});
  const content = markdownToHtml(substituted);
  return { contentType: 'HTML', content };
}
