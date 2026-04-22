/**
 * Tests for html-to-text.js — HTML to readable text conversion.
 *
 * PURPOSE: Validates the regex-based HTML-to-plain-text converter that renders
 *   email bodies in the terminal. Microsoft Graph API returns email bodies as
 *   HTML, but CLI output requires readable plain text. The converter avoids
 *   heavy DOM dependencies (jsdom/cheerio) and instead uses ordered regex
 *   replacements — these tests verify each regex stage produces correct output.
 *
 * WHAT'S TESTED:
 *   - Null/empty/plain-text passthrough (guard clauses)
 *   - Basic tag stripping and HTML entity decoding
 *   - Block elements (p, div, br) → line breaks preserving visual structure
 *   - Links preserved with URL in parentheses, with dedup when text === URL
 *   - Lists converted to Unicode bullet points
 *   - Inline formatting (<b>/<strong> → *bold*, <em>/<i> → _italic_)
 *   - <hr>, <img>, whitespace collapsing
 *   - Style/script blocks removed entirely (prevents CSS/JS leaking to output)
 *   - Real-world email HTML: generic multi-element body, Outlook MsoNormal
 *   - isHtml() detection heuristic for routing plain-text vs HTML bodies
 *
 * HOW TO DEBUG:
 *   Run a single test:
 *     npx vitest run test/unit/output/html-to-text.test.js -t "should decode"
 *   The converter applies regexes in a fixed order (see html-to-text.js lines
 *   36-96). If a test fails, check whether a prior regex consumed or mangled
 *   the input before the regex under test could match. Log intermediate `text`
 *   values in htmlToText() to trace the pipeline.
 *
 * RELATED FILES:
 *   - src/node/output/html-to-text.js  — implementation under test
 *   - src/node/output/render.js        — calls htmlToText() for plain format
 *   - src/node/output/formatter.js     — plain-text formatter that consumes
 *                                        the converted text
 *
 * Tests cover the key patterns found in email HTML:
 * - Basic tag stripping and entity decoding
 * - Block elements (p, div, br) → line breaks
 * - Links preserved with URL
 * - Lists converted to bullet points
 * - Style/script blocks removed entirely
 * - Real-world email HTML samples
 */

import { describe, it, expect } from 'vitest';
import { htmlToText, isHtml } from '../../../src/node/output/html-to-text.js';

describe('htmlToText', () => {

  // ── Guard clauses ─────────────────────────────────────────────────────────

  // WHY: Graph API may return null/undefined body for drafts or calendar-only
  // messages. The converter must not throw — it should degrade to empty string.
  it('should return empty string for null/undefined', () => {
    expect(htmlToText(null)).toBe('');
    expect(htmlToText(undefined)).toBe('');
    expect(htmlToText('')).toBe('');
  });

  // WHY: Plain-text bodies (no HTML tags) must pass through unmodified.
  // The converter uses a `/<[a-z][\s\S]*>/i` guard — if it doesn't match,
  // the input is returned as-is without entity decoding or whitespace collapse.
  it('should return plain text unchanged', () => {
    expect(htmlToText('Hello world')).toBe('Hello world');
    expect(htmlToText('Line 1\nLine 2')).toBe('Line 1\nLine 2');
  });

  // ── Basic tag stripping ────────────────────────────────────────────────────

  // WHY: After all specific element handlers run, a final `/<[^>]+>/g` regex
  // strips remaining tags. This verifies the catch-all strip works on the
  // simplest block elements (<p>, <div>).
  it('should strip simple HTML tags', () => {
    expect(htmlToText('<p>Hello</p>')).toBe('Hello');
    expect(htmlToText('<div>World</div>')).toBe('World');
  });

  // ── Block elements → line breaks ───────────────────────────────────────────

  // WHY: <br> appears in three forms across email clients: <br>, <br/>,
  // <br />. The regex `/<br\s*\/?>/gi` must match all three variants to
  // avoid swallowing line breaks in signatures and inline formatting.
  it('should convert <br> to newlines', () => {
    expect(htmlToText('Line 1<br>Line 2')).toBe('Line 1\nLine 2');
    expect(htmlToText('Line 1<br/>Line 2')).toBe('Line 1\nLine 2');
    expect(htmlToText('Line 1<br />Line 2')).toBe('Line 1\nLine 2');
  });

  // WHY: Paragraph tags are the primary structural element in email HTML.
  // </p> inserts \n\n to create visual paragraph breaks in terminal output.
  // The test counts non-blank lines to confirm a blank line separates them.
  it('should convert paragraphs to double newlines', () => {
    const result = htmlToText('<p>Para 1</p><p>Para 2</p>');
    expect(result).toContain('Para 1');
    expect(result).toContain('Para 2');
    // Should have blank line between paragraphs
    expect(result.split('\n').filter(l => l.trim()).length).toBe(2);
  });

  // ── Entity decoding ────────────────────────────────────────────────────────

  // WHY: HTML entities are decoded AFTER tag stripping (lines 82-90 in the
  // implementation). This order matters — if decoded first, &lt;script&gt;
  // would become <script> and then get processed as a real tag. Tests verify
  // &amp;, &lt;, &gt;, &quot;, &nbsp;, and numeric &#39; entities.
  it('should decode HTML entities', () => {
    // Entities only decoded when content contains HTML tags
    expect(htmlToText('<span>&amp; &lt; &gt; &quot;</span>')).toBe('& < > "');
    expect(htmlToText('<span>no&nbsp;break</span>')).toBe('no break');
    expect(htmlToText('<span>&#39;apostrophe&#39;</span>')).toBe("'apostrophe'");
  });

  // ── Link handling ──────────────────────────────────────────────────────────

  // WHY: Email links must remain clickable context in terminal output. The
  // converter renders them as "text (url)" so users can copy the URL. This
  // is critical for "click here" style links where the URL is not visible.
  it('should convert links to text with URL', () => {
    const result = htmlToText('<a href="https://example.com">Click here</a>');
    expect(result).toContain('Click here');
    expect(result).toContain('https://example.com');
  });

  // WHY: Many emails render bare URLs as <a href="url">url</a>. Without
  // dedup logic, output would be "https://x.com (https://x.com)" — redundant
  // and noisy. The converter detects text === href and emits the URL once.
  it('should not duplicate URL when link text IS the URL', () => {
    const result = htmlToText('<a href="https://example.com">https://example.com</a>');
    // Should only have the URL once, not "https://example.com (https://example.com)"
    expect(result).toBe('https://example.com');
  });

  // ── List conversion ────────────────────────────────────────────────────────

  // WHY: <li> tags are replaced with "  • " (Unicode bullet) for readable
  // terminal output. Email newsletters heavily use lists for summaries and
  // action items — bullet formatting preserves the visual hierarchy.
  it('should convert list items to bullet points', () => {
    const result = htmlToText('<ul><li>Item 1</li><li>Item 2</li></ul>');
    expect(result).toContain('• Item 1');
    expect(result).toContain('• Item 2');
  });

  // ── Dangerous/invisible block removal ──────────────────────────────────────

  // WHY: <style> blocks are stripped first (before tag removal) to prevent
  // CSS rule text like "body { color: red; }" from appearing in output.
  // The regex uses [\s\S]*? to match across newlines non-greedily.
  it('should remove style blocks entirely', () => {
    const html = '<style>body { color: red; }</style><p>Hello</p>';
    const result = htmlToText(html);
    expect(result).toBe('Hello');
    expect(result).not.toContain('color');
  });

  // WHY: <script> blocks must be removed entirely to avoid displaying
  // JavaScript code in terminal output. While email HTML rarely contains
  // scripts, some tracking pixels and AMP emails include them.
  it('should remove script blocks entirely', () => {
    const html = '<script>alert("xss")</script><p>Safe text</p>';
    const result = htmlToText(html);
    expect(result).toBe('Safe text');
    expect(result).not.toContain('alert');
  });

  // ── Inline formatting ──────────────────────────────────────────────────────

  // WHY: Bold text → *text* preserves emphasis in terminal output using
  // markdown-style markers. Both <strong> and <b> must be handled since
  // Outlook uses <b> while Gmail/modern clients prefer <strong>.
  it('should convert bold to *text*', () => {
    expect(htmlToText('<strong>Bold</strong>')).toBe('*Bold*');
    expect(htmlToText('<b>Bold</b>')).toBe('*Bold*');
  });

  // WHY: Italic text → _text_ using markdown convention. Same dual-tag issue
  // as bold — <em> (semantic) and <i> (presentational) both appear in emails.
  it('should convert italic to _text_', () => {
    expect(htmlToText('<em>Italic</em>')).toBe('_Italic_');
    expect(htmlToText('<i>Italic</i>')).toBe('_Italic_');
  });

  // ── Special elements ───────────────────────────────────────────────────────

  // WHY: <hr> becomes a line of ─ characters (Unicode box-drawing) to create
  // a visible section divider in terminal output. Email signatures often use
  // <hr> to separate the message body from the signature block.
  it('should convert <hr> to a separator line', () => {
    const result = htmlToText('Before<hr>After');
    expect(result).toContain('Before');
    expect(result).toContain('─');
    expect(result).toContain('After');
  });

  // WHY: Images can't render in a terminal. The converter shows [alt] when
  // an alt attribute exists, or [image] as a fallback. This matters for
  // emails where images carry meaningful content (e.g., inline screenshots).
  it('should handle image alt text', () => {
    expect(htmlToText('<img alt="Logo" src="logo.png">')).toBe('[Logo]');
    expect(htmlToText('<img src="photo.jpg">')).toBe('[image]');
  });

  // ── Whitespace normalization ────────────────────────────────────────────────

  // WHY: After tag removal, output may contain runs of spaces and blank lines
  // from indented source HTML. The final normalization collapses horizontal
  // whitespace and caps consecutive newlines at 2, preventing terminal output
  // from being dominated by empty space.
  it('should collapse excessive whitespace', () => {
    const html = '<p>  Multiple   spaces  </p>\n\n\n\n<p>  Here  </p>';
    const result = htmlToText(html);
    // No more than 2 consecutive newlines
    expect(result).not.toMatch(/\n{3,}/);
  });

  // ── Real-world email integration ────────────────────────────────────────────

  // WHY: Individual regex tests verify isolated rules, but real emails combine
  // many elements — styles, paragraphs, bold, lists, links, <br> — that must
  // all interact correctly. This exercises the full pipeline end-to-end with
  // a representative multi-element email body, and asserts no raw HTML leaks.
  it('should handle a realistic email HTML body', () => {
    const html = `
      <html><head><style>body{font-family:Arial}</style></head>
      <body>
        <p>Hi team,</p>
        <p>Please find the <strong>quarterly report</strong> attached.</p>
        <p>Key highlights:</p>
        <ul>
          <li>Revenue up 15%</li>
          <li>Customer satisfaction at 94%</li>
        </ul>
        <p>See details at <a href="https://reports.example.com/q4">the dashboard</a>.</p>
        <p>Best regards,<br>Alice</p>
      </body></html>
    `;
    const result = htmlToText(html);
    expect(result).toContain('Hi team,');
    expect(result).toContain('*quarterly report*');
    expect(result).toContain('• Revenue up 15%');
    expect(result).toContain('• Customer satisfaction at 94%');
    expect(result).toContain('the dashboard');
    expect(result).toContain('https://reports.example.com/q4');
    expect(result).toContain('Alice');
    // Should NOT contain any HTML tags
    expect(result).not.toMatch(/<[a-z]/i);
  });

  // WHY: Outlook Desktop generates highly non-standard HTML — MsoNormal CSS
  // classes, WordSection1 wrappers, &nbsp; as paragraph spacers, and verbose
  // <meta> tags. This is the most common source of "ugly" terminal output.
  // The test ensures Outlook-specific artifacts are stripped cleanly.
  it('should handle Microsoft Outlook HTML email patterns', () => {
    // Outlook wraps everything in tables and adds lots of style
    const html = `
      <html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8">
      <style type="text/css">.ExternalClass{width:100%}</style></head>
      <body><div class="WordSection1">
        <p class="MsoNormal">Hello,</p>
        <p class="MsoNormal">&nbsp;</p>
        <p class="MsoNormal">This is a <b>test</b> message.</p>
      </div></body></html>
    `;
    const result = htmlToText(html);
    expect(result).toContain('Hello,');
    expect(result).toContain('*test*');
    expect(result).not.toContain('MsoNormal');
    expect(result).not.toContain('ExternalClass');
  });
});

// ── isHtml detection ──────────────────────────────────────────────────────────

describe('isHtml', () => {
  // WHY: isHtml() gates whether htmlToText() runs at all. render.js calls it
  // to decide if a body needs conversion. True positives must include common
  // email wrappers (<p>, <html>, <div>).
  it('should detect HTML content', () => {
    expect(isHtml('<p>Hello</p>')).toBe(true);
    expect(isHtml('<html><body>Test</body></html>')).toBe(true);
    expect(isHtml('<div>Content</div>')).toBe(true);
  });

  // WHY: False positives would needlessly run the converter on plain-text
  // bodies, risking corruption (e.g., stripping angle brackets from math
  // like "x < y > z"). The regex requires `<[a-z]` — not just any `<` —
  // so casual less-than signs don't trigger conversion.
  it('should not detect plain text as HTML', () => {
    expect(isHtml('Hello world')).toBe(false);
    expect(isHtml('Hello < world > test')).toBe(false);
    expect(isHtml('')).toBe(false);
    expect(isHtml(null)).toBe(false);
  });
});
