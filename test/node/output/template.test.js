/**
 * PURPOSE: Tests for the markdown-to-HTML email template engine.
 * WHAT: Validates {{variable}} substitution, markdown→HTML conversion, and the
 *       full template pipeline (substitute + convert). Ensures email-safe HTML output.
 * HOW-TO-DEBUG: Each test name describes what's being verified. Failures usually mean
 *               a regex pattern broke or HTML structure changed. Check the actual vs expected
 *               output carefully — small HTML differences (extra whitespace, missing tags)
 *               indicate which conversion step failed.
 * RELATED FILES: src/node/output/template.js (the module under test),
 *                src/node/input.js (resolveBody integrates templates),
 *                src/node/cli/mail.js (CLI commands that use templates)
 */

import { describe, it, expect } from 'vitest';
import {
  substituteVariables,
  markdownToHtml,
  processTemplate,
} from '../../../src/node/output/template.js';

// ── VARIABLE SUBSTITUTION ──────────────────────────────────────────────
// Tests for substituteVariables() — replaces {{name}} placeholders with
// values from a templateVars object. Values are HTML-escaped to prevent
// XSS when embedded in HTML output.

describe('substituteVariables', () => {
  it('should substitute a single variable', () => {
    // WHY: Most basic case — one variable, one replacement. If this fails,
    // the core regex pattern is broken.
    const result = substituteVariables('Hello {{name}}!', { name: 'Jeff' });
    expect(result).toBe('Hello Jeff!');
  });

  it('should substitute multiple different variables', () => {
    // WHY: Ensures the regex replaces ALL occurrences, not just the first.
    // A non-global regex flag would cause this to fail.
    const result = substituteVariables(
      '{{greeting}} {{name}}, today is {{date}}.',
      { greeting: 'Hi', name: 'Jeff', date: '2026-04-21' }
    );
    expect(result).toBe('Hi Jeff, today is 2026-04-21.');
  });

  it('should substitute the same variable used multiple times', () => {
    // WHY: Verifies global replacement — the same {{name}} token appearing
    // twice should be replaced in both positions.
    const result = substituteVariables(
      '{{name}} said hello to {{name}}',
      { name: 'Jeff' }
    );
    expect(result).toBe('Jeff said hello to Jeff');
  });

  it('should leave missing variables intact as {{name}}', () => {
    // WHY: Missing variables should NOT be stripped or cause errors. The
    // user needs to see which variables they forgot to provide. This is
    // the Mustache/Handlebars convention for missing vars.
    const result = substituteVariables(
      'Hello {{name}}, your order {{orderId}} is ready.',
      { name: 'Jeff' }
    );
    expect(result).toBe('Hello Jeff, your order {{orderId}} is ready.');
  });

  it('should HTML-escape variable values to prevent XSS', () => {
    // WHY: Variable values come from user input (CLI flags). Without
    // escaping, malicious values like <script> would inject HTML. This
    // is a security-critical test.
    const result = substituteVariables(
      'Message: {{content}}',
      { content: '<script>alert("xss")</script>' }
    );
    expect(result).toBe(
      'Message: &lt;script&gt;alert(&quot;xss&quot;)&lt;/script&gt;'
    );
  });

  it('should escape ampersands and quotes in variable values', () => {
    // WHY: Covers the remaining HTML special characters that escapeHtml
    // must handle: & " ' — ensures the full escape map is working.
    const result = substituteVariables(
      '{{text}}',
      { text: 'A & B "quoted" \'apos\'' }
    );
    expect(result).toBe('A &amp; B &quot;quoted&quot; &#39;apos&#39;');
  });

  it('should handle empty templateVars object', () => {
    // WHY: When no variables are provided (e.g., a template used without
    // --template-vars), the function should return the template unchanged.
    const result = substituteVariables('Hello {{name}}!', {});
    expect(result).toBe('Hello {{name}}!');
  });

  it('should handle null/undefined templateVars gracefully', () => {
    // WHY: Defensive programming — resolveBody may pass undefined when
    // no --template-vars flag was used. Must not throw.
    expect(substituteVariables('Hello {{name}}!', null)).toBe('Hello {{name}}!');
    expect(substituteVariables('Hello {{name}}!', undefined)).toBe('Hello {{name}}!');
  });

  it('should handle dotted variable names like {{a.b}}', () => {
    // WHY: Dotted names are common in template systems for nested objects.
    // Our regex accepts dots in variable names so {{user.name}} works as
    // a flat key lookup in templateVars.
    const result = substituteVariables(
      '{{user.name}} at {{user.email}}',
      { 'user.name': 'Jeff', 'user.email': 'jeff@example.com' }
    );
    expect(result).toBe('Jeff at jeff@example.com');
  });

  it('should convert non-string variable values to strings', () => {
    // WHY: Template vars from JSON input may include numbers or booleans.
    // The function should coerce them to strings without error.
    const result = substituteVariables(
      'Count: {{count}}, Active: {{active}}',
      { count: 42, active: true }
    );
    expect(result).toBe('Count: 42, Active: true');
  });
});

// ── MARKDOWN TO HTML ───────────────────────────────────────────────────
// Tests for markdownToHtml() — converts markdown text to email-safe HTML
// with inline styles. Each test targets a specific markdown construct.

describe('markdownToHtml', () => {
  // Helper: extract just the body content between the wrapper div tags.
  // This makes assertions cleaner by ignoring the HTML shell.
  function bodyContent(html) {
    const match = html.match(
      /<div[^>]*>([\s\S]*)<\/div>\s*<\/body>/
    );
    return match ? match[1].trim() : html;
  }

  describe('headings', () => {
    it('should convert # to h1 with inline styles', () => {
      // WHY: Headings are the most basic block construct. The h1 should
      // have explicit font-size and margin for email client compatibility.
      const html = markdownToHtml('# Hello World');
      expect(html).toContain('<h1');
      expect(html).toContain('Hello World</h1>');
      expect(html).toContain('font-size:24px');
    });

    it('should convert ## through ###### to h2-h6', () => {
      // WHY: All 6 heading levels should work. Testing them together
      // ensures the regex ordering (h6 before h5 before ... h1) is
      // correct — wrong order would match ## as # + extra #.
      const md = '## H2\n### H3\n#### H4\n##### H5\n###### H6';
      const html = markdownToHtml(md);
      expect(html).toContain('<h2');
      expect(html).toContain('H2</h2>');
      expect(html).toContain('<h3');
      expect(html).toContain('H3</h3>');
      expect(html).toContain('<h4');
      expect(html).toContain('H4</h4>');
      expect(html).toContain('<h5');
      expect(html).toContain('H5</h5>');
      expect(html).toContain('<h6');
      expect(html).toContain('H6</h6>');
    });
  });

  describe('emphasis', () => {
    it('should convert **text** to bold', () => {
      // WHY: Bold is the most commonly used emphasis in emails.
      const html = markdownToHtml('This is **bold** text');
      expect(html).toContain('<strong>bold</strong>');
    });

    it('should convert *text* to italic', () => {
      // WHY: Italic emphasis with single asterisks.
      const html = markdownToHtml('This is *italic* text');
      expect(html).toContain('<em>italic</em>');
    });

    it('should convert __text__ to bold', () => {
      // WHY: Underscore bold is an alternative syntax that should also work.
      const html = markdownToHtml('This is __bold__ text');
      expect(html).toContain('<strong>bold</strong>');
    });

    it('should handle bold and italic in the same line', () => {
      // WHY: Mixed emphasis in one line tests that bold is processed before
      // italic — if order is wrong, **text** might partially match *text*.
      const html = markdownToHtml('**bold** and *italic* together');
      expect(html).toContain('<strong>bold</strong>');
      expect(html).toContain('<em>italic</em>');
    });
  });

  describe('links', () => {
    it('should convert [text](url) to anchor tag with inline styles', () => {
      // WHY: Links are essential in emails. The anchor tag must include
      // inline color styling since CSS classes are stripped by email clients.
      const html = markdownToHtml('[Click here](https://example.com)');
      expect(html).toContain('<a href="https://example.com"');
      expect(html).toContain('Click here</a>');
      expect(html).toContain('color:#0366d6');
    });
  });

  describe('lists', () => {
    it('should convert unordered list items to <ul><li>', () => {
      // WHY: Unordered lists with - prefix are common in email templates.
      const md = '- Item one\n- Item two\n- Item three';
      const html = markdownToHtml(md);
      expect(html).toContain('<ul');
      expect(html).toContain('<li');
      expect(html).toContain('Item one</li>');
      expect(html).toContain('Item two</li>');
      expect(html).toContain('Item three</li>');
      expect(html).toContain('</ul>');
    });

    it('should convert ordered list items to <ol><li>', () => {
      // WHY: Ordered lists with 1. prefix for numbered steps in emails.
      const md = '1. First\n2. Second\n3. Third';
      const html = markdownToHtml(md);
      expect(html).toContain('<ol');
      expect(html).toContain('<li');
      expect(html).toContain('First</li>');
      expect(html).toContain('Second</li>');
      expect(html).toContain('Third</li>');
      expect(html).toContain('</ol>');
    });

    it('should handle unordered list items with * prefix', () => {
      // WHY: Both - and * are valid markdown unordered list markers.
      const md = '* Alpha\n* Beta';
      const html = markdownToHtml(md);
      expect(html).toContain('<ul');
      expect(html).toContain('Alpha</li>');
      expect(html).toContain('Beta</li>');
    });
  });

  describe('code', () => {
    it('should convert fenced code blocks to <pre><code>', () => {
      // WHY: Code blocks must preserve whitespace and escape HTML entities
      // inside them. The pre tag handles whitespace; escapeHtml handles
      // entities.
      const md = '```\nconst x = 1;\nconsole.log(x);\n```';
      const html = markdownToHtml(md);
      expect(html).toContain('<pre');
      expect(html).toContain('<code>');
      expect(html).toContain('const x = 1;');
      expect(html).toContain('console.log(x);');
      expect(html).toContain('background:#f6f8fa');
    });

    it('should escape HTML inside code blocks', () => {
      // WHY: Code blocks often contain < and > characters (e.g., HTML
      // snippets, generics). These must be escaped so they render as
      // text, not as HTML tags.
      const md = '```\n<div class="test">&amp;</div>\n```';
      const html = markdownToHtml(md);
      expect(html).toContain('&lt;div');
      expect(html).toContain('&amp;amp;');
    });

    it('should convert `inline code` with background styling', () => {
      // WHY: Inline code within paragraphs gets a subtle background to
      // visually distinguish it from surrounding text.
      const html = markdownToHtml('Use the `npm install` command');
      expect(html).toContain('<code');
      expect(html).toContain('npm install</code>');
      expect(html).toContain('background:#f4f4f4');
    });

    it('should not process markdown inside code blocks', () => {
      // WHY: Content inside fenced code blocks is literal — **not bold**
      // should not become <strong>. This tests the placeholder extraction
      // mechanism that protects code block content.
      const md = '```\n**not bold** and *not italic*\n```';
      const html = markdownToHtml(md);
      // The ** should be escaped as literal text, not converted to <strong>
      expect(html).not.toContain('<strong>');
      expect(html).not.toContain('<em>');
    });
  });

  describe('horizontal rules', () => {
    it('should convert --- to <hr> with inline styles', () => {
      // WHY: Horizontal rules are useful visual separators in emails.
      const html = markdownToHtml('Above\n\n---\n\nBelow');
      expect(html).toContain('<hr');
      expect(html).toContain('border-top:1px solid #ccc');
    });
  });

  describe('paragraphs', () => {
    it('should wrap plain text in <p> tags', () => {
      // WHY: Text that isn't a heading, list, or other block element should
      // be wrapped in paragraph tags for proper spacing.
      const html = markdownToHtml('Just some text.');
      expect(html).toContain('<p');
      expect(html).toContain('Just some text.</p>');
    });

    it('should separate paragraphs on blank lines', () => {
      // WHY: Markdown convention — blank lines create new paragraphs.
      const html = markdownToHtml('First paragraph.\n\nSecond paragraph.');
      const body = bodyContent(html);
      // Should have two separate <p> tags
      const pCount = (body.match(/<p /g) || []).length;
      expect(pCount).toBe(2);
    });

    it('should convert single newlines to <br> within a paragraph', () => {
      // WHY: A single newline within a paragraph becomes a line break,
      // not a new paragraph. This matches GitHub-flavored markdown behavior.
      const html = markdownToHtml('Line one\nLine two');
      expect(html).toContain('Line one<br>');
      expect(html).toContain('Line two');
    });
  });

  describe('mixed content', () => {
    it('should handle a realistic email template with multiple constructs', () => {
      // WHY: Integration test — a realistic template exercises multiple
      // conversion steps in sequence. Failures here when individual tests
      // pass indicate an interaction between conversion steps.
      const md = [
        '# Meeting Summary',
        '',
        'Hi **team**,',
        '',
        'Here are the action items:',
        '',
        '1. Review the *proposal*',
        '2. Submit feedback by Friday',
        '3. Schedule follow-up',
        '',
        '---',
        '',
        'Best regards',
      ].join('\n');

      const html = markdownToHtml(md);
      expect(html).toContain('<h1');
      expect(html).toContain('Meeting Summary</h1>');
      expect(html).toContain('<strong>team</strong>');
      expect(html).toContain('<ol');
      expect(html).toContain('<em>proposal</em>');
      expect(html).toContain('<hr');
      expect(html).toContain('Best regards');
    });
  });
});

// ── EMAIL HTML WRAPPER ─────────────────────────────────────────────────
// Tests for the HTML document structure produced by markdownToHtml().
// Email clients need specific HTML structure to render correctly.

describe('email HTML wrapper', () => {
  it('should include DOCTYPE and html tags', () => {
    // WHY: A complete HTML document is required for proper rendering in
    // email clients. Missing DOCTYPE causes quirks mode in some clients.
    const html = markdownToHtml('Test');
    expect(html).toContain('<!DOCTYPE html>');
    expect(html).toContain('<html>');
    expect(html).toContain('</html>');
  });

  it('should include charset meta tag', () => {
    // WHY: Without charset declaration, special characters (accented
    // letters, emoji) may render as garbage in some email clients,
    // especially Outlook on Windows.
    const html = markdownToHtml('Test');
    expect(html).toContain('<meta charset="utf-8">');
  });

  it('should include viewport meta for mobile', () => {
    // WHY: Mobile email clients need the viewport meta tag to render
    // at the correct width instead of zooming out to desktop width.
    const html = markdownToHtml('Test');
    expect(html).toContain('viewport');
    expect(html).toContain('width=device-width');
  });

  it('should have a max-width container div with inline styles', () => {
    // WHY: Email content should be constrained to ~600px width for
    // readability. The container div provides this constraint with
    // inline styles (since email clients strip <style> blocks).
    const html = markdownToHtml('Test');
    expect(html).toContain('max-width:600px');
    expect(html).toContain('font-family:sans-serif');
  });
});

// ── FULL PIPELINE ──────────────────────────────────────────────────────
// Tests for processTemplate() — the combined substitution + conversion
// function that resolveBody() calls for .md files.

describe('processTemplate', () => {
  it('should substitute variables and convert to HTML', () => {
    // WHY: End-to-end test of the full pipeline. The variable should be
    // substituted BEFORE markdown conversion, so **{{name}}** becomes
    // <strong>Jeff</strong>.
    const result = processTemplate(
      '# Hello {{name}}\n\nWelcome to **{{company}}**!',
      { name: 'Jeff', company: 'Contoso' }
    );
    expect(result.contentType).toBe('HTML');
    expect(result.content).toContain('Hello Jeff');
    expect(result.content).toContain('<strong>Contoso</strong>');
  });

  it('should return contentType "HTML"', () => {
    // WHY: The Graph API body object requires a contentType field. This
    // must always be "HTML" since we convert markdown to HTML.
    const result = processTemplate('Simple text', {});
    expect(result.contentType).toBe('HTML');
  });

  it('should handle template with no variables', () => {
    // WHY: A markdown file without any {{vars}} is valid — it's just
    // plain markdown that gets converted to HTML without substitution.
    const result = processTemplate('# No vars here\n\nJust text.', {});
    expect(result.contentType).toBe('HTML');
    expect(result.content).toContain('No vars here');
    expect(result.content).toContain('Just text.');
  });

  it('should handle null templateVars', () => {
    // WHY: When --template-vars is not provided, resolveBody passes
    // undefined/null. processTemplate must handle this gracefully.
    const result = processTemplate('Hello {{name}}', null);
    expect(result.contentType).toBe('HTML');
    // Variable should remain as-is since no vars were provided
    expect(result.content).toContain('{{name}}');
  });
});

// ── EDGE CASES ─────────────────────────────────────────────────────────
// Tests for boundary conditions and unusual inputs that could trip up
// the regex-based converter.

describe('edge cases', () => {
  it('should handle empty template string', () => {
    // WHY: An empty .md file should produce a valid (empty) HTML document,
    // not throw an error.
    const result = processTemplate('', {});
    expect(result.contentType).toBe('HTML');
    expect(result.content).toContain('<!DOCTYPE html>');
  });

  it('should handle template with only whitespace', () => {
    // WHY: A template with just spaces/newlines should produce valid HTML
    // without crashing on empty regex matches.
    const result = processTemplate('   \n\n   ', {});
    expect(result.contentType).toBe('HTML');
  });

  it('should handle special characters in variable values', () => {
    // WHY: Real-world variable values often contain special characters
    // (currency symbols, non-ASCII letters). These should pass through
    // correctly after HTML escaping.
    const result = substituteVariables(
      'Price: {{price}}',
      { price: '€1,000 — special "offer"' }
    );
    // € and — should pass through; " should be escaped
    expect(result).toContain('€1,000');
    expect(result).toContain('&quot;offer&quot;');
  });

  it('should handle CRLF line endings', () => {
    // WHY: Windows creates files with \r\n line endings. The markdown
    // converter normalizes to \n before processing, so line-start regex
    // anchors work correctly.
    const html = markdownToHtml('# Title\r\n\r\nBody text\r\n');
    expect(html).toContain('<h1');
    expect(html).toContain('Title</h1>');
    expect(html).toContain('Body text');
  });

  it('should handle a long template without performance issues', () => {
    // WHY: Templates could be lengthy (multi-page reports). The converter
    // should handle them without catastrophic regex backtracking.
    const lines = [];
    for (let i = 0; i < 100; i++) {
      lines.push(`## Section ${i}`);
      lines.push('');
      lines.push(`This is paragraph ${i} with **bold** and *italic*.`);
      lines.push('');
    }
    const md = lines.join('\n');
    const start = Date.now();
    const html = markdownToHtml(md);
    const elapsed = Date.now() - start;

    // Should complete in under 1 second even with 100 sections
    expect(elapsed).toBeLessThan(1000);
    expect(html).toContain('Section 0');
    expect(html).toContain('Section 99');
  });

  it('should not treat single braces as template variables', () => {
    // WHY: JSON or code snippets in templates may contain single braces.
    // Only {{double}} braces should be treated as variables.
    const result = substituteVariables(
      'Code: {notAVar} and {{realVar}}',
      { realVar: 'yes' }
    );
    expect(result).toBe('Code: {notAVar} and yes');
  });

  it('should handle adjacent variables with no space', () => {
    // WHY: Variables placed next to each other without spaces should each
    // be independently substituted.
    const result = substituteVariables(
      '{{first}}{{last}}',
      { first: 'John', last: 'Doe' }
    );
    expect(result).toBe('JohnDoe');
  });
});
