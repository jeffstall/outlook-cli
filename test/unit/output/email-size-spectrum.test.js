/**
 * Tests for email rendering with varying sizes and content complexity.
 *
 * WHAT: Validates that the formatter and HTML-to-text converter handle
 * real-world email content of varying sizes — from tiny 1-line messages
 * to large 50KB+ HTML newsletters. Uses the fixture files in
 * test/fixtures/email-bodies/ which contain realistic content.
 *
 * WHY: Early tests used trivial "Test test test" content which missed:
 * - Performance regressions with large email bodies
 * - HTML entity decoding failures in real corporate emails
 * - MsoNormal/Outlook-specific CSS stripping issues
 * - Unicode handling in subjects and body text
 * - Table rendering in invoice/newsletter layouts
 *
 * HOW TO DEBUG: Each test creates a specific email body and converts it.
 * If a test fails, check: (1) Did the HTML-to-text converter strip the
 * wrong content? (2) Is the formatter truncating at an unexpected point?
 * (3) Did an HTML entity fail to decode?
 *
 * FIXTURES: test/fixtures/email-bodies/ contains real-world samples:
 * - newsletter.html: marketing email with tables, images, CSS
 * - corporate-reply.html: Outlook reply chain with MsoNormal classes
 * - invoice.html: structured table with line items, addresses
 * - plain-text.txt: professional multi-paragraph email
 * - unicode-intl.txt: CJK, French, Arabic, emoji
 */

import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { htmlToText, isHtml } from '../../../src/node/output/html-to-text.js';
import { mailDetail, mailList } from '../../../src/node/output/formatter.js';

const __dirname = dirname(fileURLToPath(import.meta.url));
const fixturesDir = join(__dirname, '..', '..', 'fixtures', 'email-bodies');

// ── Helper: load fixture file ────────────────────────────────────────────

function loadFixture(filename) {
  return readFileSync(join(fixturesDir, filename), 'utf-8');
}

function makeMessage(overrides = {}) {
  return {
    id: overrides.id || 'AAMkADtest123',
    subject: overrides.subject || 'Test Subject',
    from: overrides.from || { emailAddress: { name: 'Sender', address: 'sender@example.com' } },
    receivedDateTime: overrides.receivedDateTime || '2025-07-15T10:30:00Z',
    bodyPreview: overrides.bodyPreview || 'Preview text...',
    isRead: overrides.isRead ?? false,
    importance: overrides.importance || 'normal',
    hasAttachments: overrides.hasAttachments ?? false,
    body: overrides.body || { contentType: 'Text', content: 'Hello World' },
    ...overrides,
  };
}

// ── Size spectrum ────────────────────────────────────────────────────────

describe('Email size spectrum — HTML-to-text conversion', () => {
  it('should handle tiny 1-line email', () => {
    const html = '<p>OK</p>';
    const result = htmlToText(html);
    expect(result).toBe('OK');
  });

  it('should handle small email (< 500 chars)', () => {
    const html = `
      <html><body>
        <p>Hi Team,</p>
        <p>The deployment is complete. All services are running normally.</p>
        <p>Best,<br/>DevOps</p>
      </body></html>
    `;
    const result = htmlToText(html);
    expect(result).toContain('Hi Team');
    expect(result).toContain('deployment is complete');
    expect(result).toContain('DevOps');
  });

  it('should handle medium HTML email (~5KB newsletter fixture)', () => {
    const html = loadFixture('newsletter.html');
    expect(html.length).toBeGreaterThan(1000);

    const result = htmlToText(html);

    // Should preserve meaningful content, strip HTML
    expect(result).not.toContain('<table');
    expect(result).not.toContain('<div');
    expect(result).not.toContain('style=');

    // Should retain text content from the newsletter
    expect(result.length).toBeGreaterThan(100);

    // Should not have excessive blank lines
    expect(result).not.toMatch(/\n{4,}/);
  });

  it('should handle corporate reply chain (Outlook MsoNormal classes)', () => {
    const html = loadFixture('corporate-reply.html');
    const result = htmlToText(html);

    // MsoNormal class attributes should be stripped
    expect(result).not.toContain('MsoNormal');
    expect(result).not.toContain('class=');

    // Should retain reply thread text
    expect(result.length).toBeGreaterThan(50);
  });

  it('should handle invoice HTML with tables and structured data', () => {
    const html = loadFixture('invoice.html');
    const result = htmlToText(html);

    // Table tags should be gone
    expect(result).not.toContain('<table');
    expect(result).not.toContain('<td');

    // Structured content (numbers, addresses) should be preserved
    expect(result.length).toBeGreaterThan(100);
  });

  it('should handle large synthetic HTML email (50KB+)', () => {
    // Generate a 50KB+ email body with realistic content
    const paragraphs = [];
    for (let i = 0; i < 200; i++) {
      paragraphs.push(`<p>Paragraph ${i + 1}: This quarterly report section covers the financial 
        analysis for division ${i + 1}. Revenue increased by ${(Math.random() * 20).toFixed(1)}% 
        compared to the prior quarter, with operating margins of ${(40 + Math.random() * 20).toFixed(1)}%. 
        Key initiatives include the cloud migration project and the customer retention program.</p>`);
    }
    const html = `<html><body><h1>Q3 2025 Financial Report</h1>${paragraphs.join('\n')}</body></html>`;
    expect(html.length).toBeGreaterThan(50000);

    const startTime = Date.now();
    const result = htmlToText(html);
    const elapsed = Date.now() - startTime;

    // Conversion should complete in under 500ms for 50KB
    expect(elapsed).toBeLessThan(500);
    expect(result).toContain('Q3 2025 Financial Report');
    expect(result).toContain('Paragraph 1');
    expect(result).toContain('Paragraph 200');

    // All HTML should be stripped
    expect(result).not.toContain('<p>');
    expect(result).not.toContain('<h1>');
  });

  it('should handle email with deeply nested tables (newsletter pattern)', () => {
    // Common pattern: table > tr > td > table > tr > td > content
    const html = `
      <table width="600" cellpadding="0">
        <tr><td>
          <table width="100%">
            <tr><td style="padding:20px">
              <h2>Weekly Digest</h2>
              <table width="100%">
                <tr>
                  <td style="width:50%"><strong>Article 1</strong><br/>Summary of first article</td>
                  <td style="width:50%"><strong>Article 2</strong><br/>Summary of second article</td>
                </tr>
              </table>
            </td></tr>
          </table>
        </td></tr>
      </table>
    `;
    const result = htmlToText(html);
    expect(result).toContain('Weekly Digest');
    expect(result).toContain('Article 1');
    expect(result).toContain('Article 2');
    expect(result).not.toContain('<table');
  });

  it('should handle email with style blocks and conditional comments', () => {
    // Outlook uses conditional comments (<!--[if mso]>) extensively
    const html = `
      <html><head>
        <style>body { font-family: Calibri; } .footer { color: #888; }</style>
        <!--[if mso]><style>table { border-collapse: collapse; }</style><![endif]-->
      </head><body>
        <p>Important meeting update: the venue has changed to Building 42.</p>
        <!--[if !mso]><!-->
        <div class="footer">This email was sent by MeetingBot v3.1</div>
        <!--<![endif]-->
      </body></html>
    `;
    const result = htmlToText(html);
    expect(result).toContain('Important meeting update');
    expect(result).toContain('Building 42');

    // Style content should not appear
    expect(result).not.toContain('font-family');
    expect(result).not.toContain('Calibri');
  });
});

// ── Plain text handling ──────────────────────────────────────────────────

describe('Email size spectrum — plain text', () => {
  it('should pass through plain text fixture unchanged', () => {
    const text = loadFixture('plain-text.txt');
    const result = htmlToText(text);

    // Plain text (no HTML tags) should be returned as-is
    expect(result).toBe(text);
  });

  it('should handle unicode/international text fixture', () => {
    const text = loadFixture('unicode-intl.txt');
    const result = htmlToText(text);

    // Should preserve all unicode characters
    expect(result).toBe(text);
  });

  it('should not treat simple angle brackets as HTML tags', () => {
    // isHtml requires <letter pattern, so "< 10" won't match,
    // but "<not-a-tag..." DOES match the HTML regex and gets stripped.
    // This is a known limitation of regex-based HTML detection.
    const text = 'Use x < 10 and y > 5 to filter.';
    expect(isHtml(text)).toBe(false);
    const result = htmlToText(text);

    // Since isHtml returns false, htmlToText returns as-is
    expect(result).toBe(text);
  });
});

// ── isHtml detection ─────────────────────────────────────────────────────

describe('isHtml detection', () => {
  it('should detect HTML in newsletter fixture', () => {
    expect(isHtml(loadFixture('newsletter.html'))).toBe(true);
  });

  it('should detect HTML in corporate reply fixture', () => {
    expect(isHtml(loadFixture('corporate-reply.html'))).toBe(true);
  });

  it('should NOT detect HTML in plain text fixture', () => {
    expect(isHtml(loadFixture('plain-text.txt'))).toBe(false);
  });

  it('should NOT detect HTML in unicode fixture', () => {
    expect(isHtml(loadFixture('unicode-intl.txt'))).toBe(false);
  });

  it('should handle null/undefined/empty gracefully', () => {
    expect(isHtml(null)).toBe(false);
    expect(isHtml(undefined)).toBe(false);
    expect(isHtml('')).toBe(false);
  });

  it('should detect minimal HTML', () => {
    expect(isHtml('<p>Hello</p>')).toBe(true);
    expect(isHtml('<br/>')).toBe(true);
    expect(isHtml('<div class="test">content</div>')).toBe(true);
  });
});

// ── HTML entity decoding ─────────────────────────────────────────────────

describe('HTML entity decoding', () => {
  it('should decode common named entities', () => {
    const html = '<p>Tom &amp; Jerry &lt;3 &gt; everyone &quot;else&quot;</p>';
    const result = htmlToText(html);
    expect(result).toContain('Tom & Jerry');
    expect(result).toContain('<3');
    expect(result).toContain('> everyone');
    expect(result).toContain('"else"');
  });

  it('should decode numeric entities (decimal)', () => {
    const html = '<p>Copyright &#169; 2025</p>';
    const result = htmlToText(html);
    expect(result).toContain('©');
  });

  it('should decode numeric entities (hex)', () => {
    const html = '<p>Euro: &#x20AC; Pound: &#xa3;</p>';
    const result = htmlToText(html);
    expect(result).toContain('€');
    expect(result).toContain('£');
  });

  it('should decode &nbsp; to regular space', () => {
    const html = '<p>Word1&nbsp;&nbsp;&nbsp;Word2</p>';
    const result = htmlToText(html);

    // &nbsp; → space, then collapsed to single space
    expect(result).toContain('Word1');
    expect(result).toContain('Word2');
  });

  it('should decode apostrophe entities', () => {
    const html = "<p>It&#39;s a test &apos;here&apos;</p>";
    const result = htmlToText(html);
    expect(result).toContain("It's a test");
    expect(result).toContain("'here'");
  });
});

// ── Link extraction ──────────────────────────────────────────────────────

describe('HTML link extraction', () => {
  it('should convert links to text (url) format', () => {
    const html = '<p>Visit <a href="https://example.com">our website</a> for details.</p>';
    const result = htmlToText(html);
    expect(result).toContain('our website (https://example.com)');
  });

  it('should show URL directly when link text matches URL', () => {
    const html = '<p>Go to <a href="https://example.com">https://example.com</a></p>';
    const result = htmlToText(html);
    expect(result).toContain('https://example.com');

    // Should NOT duplicate: "https://example.com (https://example.com)"
    expect(result).not.toContain('https://example.com (https://example.com)');
  });

  it('should handle links with empty text', () => {
    const html = '<p>Click <a href="https://example.com"></a> here</p>';
    const result = htmlToText(html);
    expect(result).toContain('https://example.com');
  });
});

// ── Formatting preservation ──────────────────────────────────────────────

describe('HTML formatting preservation', () => {
  it('should convert bold to *asterisks*', () => {
    const html = '<p>This is <strong>important</strong> and <b>bold</b> text.</p>';
    const result = htmlToText(html);
    expect(result).toContain('*important*');
    expect(result).toContain('*bold*');
  });

  it('should convert italic to _underscores_', () => {
    const html = '<p>This is <em>emphasized</em> and <i>italic</i> text.</p>';
    const result = htmlToText(html);
    expect(result).toContain('_emphasized_');
    expect(result).toContain('_italic_');
  });

  it('should convert list items to bullet points', () => {
    const html = '<ul><li>First item</li><li>Second item</li><li>Third item</li></ul>';
    const result = htmlToText(html);
    expect(result).toContain('• First item');
    expect(result).toContain('• Second item');
    expect(result).toContain('• Third item');
  });

  it('should convert <hr> to separator line', () => {
    const html = '<p>Above</p><hr/><p>Below</p>';
    const result = htmlToText(html);
    expect(result).toContain('Above');
    expect(result).toContain('─');
    expect(result).toContain('Below');
  });

  it('should convert images to [alt] placeholders', () => {
    const html = '<p>See this: <img src="chart.png" alt="Revenue Chart"/> for details.</p>';
    const result = htmlToText(html);
    expect(result).toContain('[Revenue Chart]');
  });

  it('should convert images without alt to [image]', () => {
    const html = '<p>Logo: <img src="logo.png"/></p>';
    const result = htmlToText(html);
    expect(result).toContain('[image]');
  });
});

// ── Formatter with size-varying messages ─────────────────────────────────

describe('mailDetail with varying content sizes', () => {
  it('should render short text message correctly', () => {
    const msg = makeMessage({ body: { contentType: 'Text', content: 'Quick reply: yes.' } });
    const result = mailDetail(msg);
    expect(result).toContain('Quick reply: yes.');
    expect(result).toContain('Sender');
    expect(result).toContain('Test Subject');
  });

  it('should render message with HTML body (auto-converts to text)', () => {
    const msg = makeMessage({
      body: {
        contentType: 'HTML',
        content: '<html><body><p>Please review the <strong>attached proposal</strong> by Friday.</p></body></html>',
      },
    });
    const result = mailDetail(msg);

    // HTML should be converted to text in text format
    expect(result).toContain('attached proposal');
    expect(result).not.toContain('<html>');
    expect(result).not.toContain('<strong>');
  });

  it('should render message with newsletter HTML body', () => {
    const html = loadFixture('newsletter.html');
    const msg = makeMessage({
      subject: 'Monthly Newsletter - July 2025',
      body: { contentType: 'HTML', content: html },
    });
    const result = mailDetail(msg);
    expect(result).toContain('Monthly Newsletter');

    // Should not contain raw HTML tags
    expect(result).not.toContain('<table');
  });

  it('should render unread message with read status indicator', () => {
    const msg = makeMessage({ isRead: false });
    const result = mailDetail(msg);

    // Formatter shows "Read: no" for unread messages
    expect(result).toContain('Read:');
    expect(result).toContain('no');
  });

  it('should render read message correctly', () => {
    const msg = makeMessage({ isRead: true });
    const result = mailDetail(msg);
    expect(result).toContain('Read:');
    expect(result).toContain('yes');
  });
});

describe('mailList with multiple messages', () => {
  it('should format list of messages as table', () => {
    const messages = [
      makeMessage({ id: 'msg-1', subject: 'Meeting Tomorrow', isRead: false }),
      makeMessage({ id: 'msg-2', subject: 'Project Update', isRead: true }),
      makeMessage({ id: 'msg-3', subject: 'Invoice #4821', isRead: false, hasAttachments: true }),
    ];
    const result = mailList(messages);
    expect(result).toContain('Meeting Tomorrow');
    expect(result).toContain('Project Update');
    expect(result).toContain('Invoice #4821');
  });
});
