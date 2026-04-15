/**
 * HTML-to-text converter for CLI display.
 *
 * Converts HTML email bodies to readable plain text using simple regex-based
 * stripping. This is NOT a full HTML parser — it handles the common patterns
 * found in email HTML (paragraphs, line breaks, links, lists, tables) without
 * requiring heavy dependencies like jsdom or cheerio.
 *
 * Design rationale:
 *   - Email HTML is a constrained subset of HTML (no scripts, limited CSS)
 *   - A full DOM parser adds 1-2MB of dependencies for a CLI tool
 *   - Simple regex handles 90%+ of real-world email HTML adequately
 *   - The --plain flag requests plain text from Graph API as a better alternative
 *
 * Limitations:
 *   - Nested tables render as flat text (acceptable for email)
 *   - Complex CSS layouts lose structure (use --plain for critical formatting)
 *   - Images are shown as [alt text] or [image] placeholders
 */

/**
 * Convert HTML to readable plain text.
 *
 * @param {string} html - HTML content from email body
 * @returns {string} Plain text approximation
 */
export function htmlToText(html) {
  if (!html) return '';

  // If it doesn't look like HTML, return as-is
  if (!/<[a-z][\s\S]*>/i.test(html)) return html;

  let text = html;

  // Remove style and script blocks entirely
  text = text.replace(/<style[\s\S]*?<\/style>/gi, '');
  text = text.replace(/<script[\s\S]*?<\/script>/gi, '');

  // Remove HTML comments
  text = text.replace(/<!--[\s\S]*?-->/g, '');

  // Convert common block elements to line breaks
  text = text.replace(/<br\s*\/?>/gi, '\n');
  text = text.replace(/<\/p>/gi, '\n\n');
  text = text.replace(/<\/div>/gi, '\n');
  text = text.replace(/<\/h[1-6]>/gi, '\n\n');
  text = text.replace(/<\/tr>/gi, '\n');
  text = text.replace(/<\/li>/gi, '\n');

  // Convert list items to bullet points
  text = text.replace(/<li[^>]*>/gi, '  • ');

  // Convert links: <a href="url">text</a> → text (url)
  text = text.replace(/<a[^>]+href="([^"]*)"[^>]*>([^<]*)<\/a>/gi, (_, url, linkText) => {
    const trimmedText = linkText.trim();
    const trimmedUrl = url.trim();
    // Skip if link text IS the URL (common in emails)
    if (trimmedText === trimmedUrl || trimmedText === '') return trimmedUrl;
    return `${trimmedText} (${trimmedUrl})`;
  });

  // Convert images to [alt] or [image]
  text = text.replace(/<img[^>]+alt="([^"]*)"[^>]*>/gi, '[$1]');
  text = text.replace(/<img[^>]*>/gi, '[image]');

  // Convert <hr> to a separator line
  text = text.replace(/<hr[^>]*>/gi, '\n' + '─'.repeat(40) + '\n');

  // Convert table cells: add spacing between td/th
  text = text.replace(/<\/t[dh]>/gi, '\t');

  // Convert <strong>/<b> to *text*
  text = text.replace(/<(?:strong|b)>([\s\S]*?)<\/(?:strong|b)>/gi, '*$1*');

  // Convert <em>/<i> to _text_
  text = text.replace(/<(?:em|i)>([\s\S]*?)<\/(?:em|i)>/gi, '_$1_');

  // Strip remaining HTML tags
  text = text.replace(/<[^>]+>/g, '');

  // Decode common HTML entities
  text = text.replace(/&nbsp;/gi, ' ');
  text = text.replace(/&amp;/gi, '&');
  text = text.replace(/&lt;/gi, '<');
  text = text.replace(/&gt;/gi, '>');
  text = text.replace(/&quot;/gi, '"');
  text = text.replace(/&#39;/gi, "'");
  text = text.replace(/&apos;/gi, "'");
  text = text.replace(/&#x([0-9a-f]+);/gi, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
  text = text.replace(/&#(\d+);/gi, (_, dec) => String.fromCharCode(parseInt(dec)));

  // Normalize whitespace
  text = text.replace(/[ \t]+/g, ' ');           // collapse horizontal whitespace
  text = text.replace(/\n[ \t]+/g, '\n');         // trim leading whitespace on lines
  text = text.replace(/[ \t]+\n/g, '\n');         // trim trailing whitespace on lines
  text = text.replace(/\n{3,}/g, '\n\n');         // collapse multiple blank lines

  return text.trim();
}

/**
 * Check if content appears to be HTML.
 *
 * @param {string} content - Text to check
 * @returns {boolean} True if content contains HTML tags
 */
export function isHtml(content) {
  if (!content) return false;
  return /<[a-z][\s\S]*>/i.test(content);
}
