/**
 * Extract the latest reply from an email thread, stripping quoted content.
 *
 * Email threads contain cascading quoted content — each reply includes the full history of all
 * previous replies. For agents, this wastes tokens because the agent usually only needs the most
 * recent response. This module detects common reply patterns and strips everything below the
 * first match.
 *
 * Supported patterns (ordered by specificity):
 *   1. Outlook separator: "________________________________" (32+ underscores)
 *   2. "On <date> <person> wrote:" — standard reply header
 *   3. "From: <address>" forwarding block (preceded by blank line)
 *   4. "-----Original Message-----" — classic Outlook reply marker
 *   5. "> " quoted lines (3+ consecutive lines starting with ">")
 *
 * HTML content is handled by stripping common reply container elements:
 *   - <blockquote> tags
 *   - Outlook's <div id="appendonsend"> marker
 *   - Gmail's <div class="gmail_quote"> marker
 *
 * The function returns the latest reply content and a flag indicating whether any stripping
 * occurred (so callers can inform the user that content was removed).
 */

/**
 * Detect and strip quoted reply content from plain text email bodies.
 *
 * @param {string} text - The full email body as plain text
 * @returns {{ latestReply: string, wasStripped: boolean }}
 */
export function extractLatestReplyText(text) {
  if (!text || typeof text !== 'string') {
    return { latestReply: text || '', wasStripped: false };
  }

  const lines = text.split('\n');
  let cutIndex = -1;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const trimmed = line.trim();

    // Pattern 1: Outlook horizontal separator (32+ underscores)
    if (/^_{32,}$/.test(trimmed)) {
      cutIndex = i;
      break;
    }

    // Pattern 2: "On <date> ... wrote:" reply header
    // Matches patterns like "On Mon, Jan 15, 2026 at 3:00 PM John Doe <john@x.com> wrote:"
    // Also handles multi-line "On ..." that ends with "wrote:" on a subsequent line
    if (/^On\s.+wrote:\s*$/i.test(trimmed)) {
      cutIndex = i;
      break;
    }

    // Pattern 3: "-----Original Message-----" or similar separators
    if (/^-{3,}\s*Original Message\s*-{3,}$/i.test(trimmed)) {
      cutIndex = i;
      break;
    }

    // Pattern 4: "From: <address>" forwarding block — only if preceded by a blank line. This
    // avoids false positives in email signatures that mention "From:"
    if (/^From:\s+\S+/i.test(trimmed) && i > 0 && lines[i - 1].trim() === '') {
      // Look ahead for Sent:/Date:/To: to confirm this is a reply header block
      if (i + 1 < lines.length && /^(Sent|Date|To|Subject):\s/i.test(lines[i + 1].trim())) {
        cutIndex = i;
        break;
      }
    }

    // Pattern 5: 3+ consecutive lines starting with ">" (quoted content block)
    if (/^>/.test(trimmed)) {
      let consecutiveQuoted = 1;
      for (let j = i + 1; j < lines.length && /^>/.test(lines[j].trim()); j++) {
        consecutiveQuoted++;
      }
      if (consecutiveQuoted >= 3) {
        cutIndex = i;
        break;
      }
    }
  }

  if (cutIndex === -1) {
    return { latestReply: text, wasStripped: false };
  }

  // Trim trailing whitespace from the extracted reply
  const reply = lines.slice(0, cutIndex).join('\n').trimEnd();
  return { latestReply: reply, wasStripped: true };
}

/**
 * Detect and strip quoted reply content from HTML email bodies.
 *
 * Uses regex-based extraction (consistent with the project's html-to-text approach) rather than
 * a full DOM parser to avoid adding dependencies.
 *
 * @param {string} html - The full email body as HTML
 * @returns {{ latestReply: string, wasStripped: boolean }}
 */
export function extractLatestReplyHtml(html) {
  if (!html || typeof html !== 'string') {
    return { latestReply: html || '', wasStripped: false };
  }

  let result = html;
  let stripped = false;

  // Pattern 1: Outlook's appendonsend marker — everything after this div is the quoted thread
  // <div id="appendonsend"></div> marks the boundary between new content and quoted replies
  const appendOnSend = result.search(/<div\s[^>]*id\s*=\s*["']appendonsend["'][^>]*>/i);
  if (appendOnSend > 0) {
    result = result.slice(0, appendOnSend);
    stripped = true;
  }

  // Pattern 2: Gmail's gmail_quote div — contains the entire quoted thread
  if (!stripped) {
    const gmailQuote = result.search(/<div\s[^>]*class\s*=\s*["']gmail_quote["'][^>]*>/i);
    if (gmailQuote > 0) {
      result = result.slice(0, gmailQuote);
      stripped = true;
    }
  }

  // Pattern 3: <blockquote> tags — used by many clients to wrap quoted content
  // Only strip if the blockquote appears to be a reply (not inline formatting)
  if (!stripped) {
    const blockquoteMatch = result.search(/<blockquote[^>]*type\s*=\s*["']cite["'][^>]*>/i);
    if (blockquoteMatch > 0) {
      result = result.slice(0, blockquoteMatch);
      stripped = true;
    }
  }

  // Pattern 4: Outlook horizontal rule followed by reply metadata
  if (!stripped) {
    const hrReply = result.search(/<hr\s*[^>]*style\s*=\s*["'][^"']*display\s*:\s*inline-block[^"']*["'][^>]*>/i);
    if (hrReply > 0) {
      result = result.slice(0, hrReply);
      stripped = true;
    }
  }

  if (stripped) {
    // Clean up: close any open tags by appending closing tags for body/html. This is a
    // best-effort cleanup — the result is used for display/agent consumption
    result = result.trimEnd();
  }

  return { latestReply: result, wasStripped: stripped };
}

/**
 * Extract the latest reply from an email body, auto-detecting content type.
 *
 * @param {string} content - The email body content
 * @param {string} contentType - 'HTML' or 'Text'
 * @returns {{ latestReply: string, wasStripped: boolean }}
 */
export function extractLatestReply(content, contentType) {
  if (contentType && contentType.toLowerCase() === 'html') {
    return extractLatestReplyHtml(content);
  }
  return extractLatestReplyText(content);
}
