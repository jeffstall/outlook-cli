/**
 * Tests for html-to-text.js — HTML to readable text conversion.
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
  it('should return empty string for null/undefined', () => {
    expect(htmlToText(null)).toBe('');
    expect(htmlToText(undefined)).toBe('');
    expect(htmlToText('')).toBe('');
  });

  it('should return plain text unchanged', () => {
    expect(htmlToText('Hello world')).toBe('Hello world');
    expect(htmlToText('Line 1\nLine 2')).toBe('Line 1\nLine 2');
  });

  it('should strip simple HTML tags', () => {
    expect(htmlToText('<p>Hello</p>')).toBe('Hello');
    expect(htmlToText('<div>World</div>')).toBe('World');
  });

  it('should convert <br> to newlines', () => {
    expect(htmlToText('Line 1<br>Line 2')).toBe('Line 1\nLine 2');
    expect(htmlToText('Line 1<br/>Line 2')).toBe('Line 1\nLine 2');
    expect(htmlToText('Line 1<br />Line 2')).toBe('Line 1\nLine 2');
  });

  it('should convert paragraphs to double newlines', () => {
    const result = htmlToText('<p>Para 1</p><p>Para 2</p>');
    expect(result).toContain('Para 1');
    expect(result).toContain('Para 2');
    // Should have blank line between paragraphs
    expect(result.split('\n').filter(l => l.trim()).length).toBe(2);
  });

  it('should decode HTML entities', () => {
    // Entities only decoded when content contains HTML tags
    expect(htmlToText('<span>&amp; &lt; &gt; &quot;</span>')).toBe('& < > "');
    expect(htmlToText('<span>no&nbsp;break</span>')).toBe('no break');
    expect(htmlToText('<span>&#39;apostrophe&#39;</span>')).toBe("'apostrophe'");
  });

  it('should convert links to text with URL', () => {
    const result = htmlToText('<a href="https://example.com">Click here</a>');
    expect(result).toContain('Click here');
    expect(result).toContain('https://example.com');
  });

  it('should not duplicate URL when link text IS the URL', () => {
    const result = htmlToText('<a href="https://example.com">https://example.com</a>');
    // Should only have the URL once, not "https://example.com (https://example.com)"
    expect(result).toBe('https://example.com');
  });

  it('should convert list items to bullet points', () => {
    const result = htmlToText('<ul><li>Item 1</li><li>Item 2</li></ul>');
    expect(result).toContain('• Item 1');
    expect(result).toContain('• Item 2');
  });

  it('should remove style blocks entirely', () => {
    const html = '<style>body { color: red; }</style><p>Hello</p>';
    const result = htmlToText(html);
    expect(result).toBe('Hello');
    expect(result).not.toContain('color');
  });

  it('should remove script blocks entirely', () => {
    const html = '<script>alert("xss")</script><p>Safe text</p>';
    const result = htmlToText(html);
    expect(result).toBe('Safe text');
    expect(result).not.toContain('alert');
  });

  it('should convert bold to *text*', () => {
    expect(htmlToText('<strong>Bold</strong>')).toBe('*Bold*');
    expect(htmlToText('<b>Bold</b>')).toBe('*Bold*');
  });

  it('should convert italic to _text_', () => {
    expect(htmlToText('<em>Italic</em>')).toBe('_Italic_');
    expect(htmlToText('<i>Italic</i>')).toBe('_Italic_');
  });

  it('should convert <hr> to a separator line', () => {
    const result = htmlToText('Before<hr>After');
    expect(result).toContain('Before');
    expect(result).toContain('─');
    expect(result).toContain('After');
  });

  it('should handle image alt text', () => {
    expect(htmlToText('<img alt="Logo" src="logo.png">')).toBe('[Logo]');
    expect(htmlToText('<img src="photo.jpg">')).toBe('[image]');
  });

  it('should collapse excessive whitespace', () => {
    const html = '<p>  Multiple   spaces  </p>\n\n\n\n<p>  Here  </p>';
    const result = htmlToText(html);
    // No more than 2 consecutive newlines
    expect(result).not.toMatch(/\n{3,}/);
  });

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

describe('isHtml', () => {
  it('should detect HTML content', () => {
    expect(isHtml('<p>Hello</p>')).toBe(true);
    expect(isHtml('<html><body>Test</body></html>')).toBe(true);
    expect(isHtml('<div>Content</div>')).toBe(true);
  });

  it('should not detect plain text as HTML', () => {
    expect(isHtml('Hello world')).toBe(false);
    expect(isHtml('Hello < world > test')).toBe(false);
    expect(isHtml('')).toBe(false);
    expect(isHtml(null)).toBe(false);
  });
});
