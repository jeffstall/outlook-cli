/**
 * Tests for reply extraction — extracting only the latest reply from email threads.
 *
 * These tests verify the extractLatestReplyText and extractLatestReplyHtml
 * functions that power the `mail read --latest-reply` feature.
 */

import { describe, it, expect } from 'vitest';
import {
  extractLatestReplyText,
  extractLatestReplyHtml,
  extractLatestReply,
} from '../../../src/node/output/reply-extract.js';

describe('extractLatestReplyText', () => {
  it('should return original text when no reply markers found', () => {
    const text = 'Hello, this is a simple email.\nNo reply chain here.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe(text);
    expect(wasStripped).toBe(false);
  });

  it('should handle null and empty input gracefully', () => {
    expect(extractLatestReplyText(null).latestReply).toBe('');
    expect(extractLatestReplyText('').latestReply).toBe('');
    expect(extractLatestReplyText(undefined).latestReply).toBe('');
  });

  it('should strip at Outlook underscore separator', () => {
    const text = 'Thanks for the update!\n\n________________________________\nFrom: Alice <alice@corp.com>\nSent: Monday, January 15, 2026\nTo: Bob <bob@corp.com>\nSubject: Re: Project\n\nOriginal message content here.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('Thanks for the update!');
    expect(wasStripped).toBe(true);
  });

  it('should strip at "On ... wrote:" reply header', () => {
    const text = 'Sounds good, let\'s proceed.\n\nOn Mon, Jan 15, 2026 at 3:00 PM John Doe <john@example.com> wrote:\n> Previous message content\n> More quoted text';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('Sounds good, let\'s proceed.');
    expect(wasStripped).toBe(true);
  });

  it('should strip at "-----Original Message-----" separator', () => {
    const text = 'Got it, thanks!\n\n-----Original Message-----\nFrom: sender@example.com\nSubject: Re: Question\n\nOriginal question here.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('Got it, thanks!');
    expect(wasStripped).toBe(true);
  });

  it('should strip at From: forwarding block preceded by blank line', () => {
    const text = 'I agree with this plan.\n\nFrom: manager@corp.com\nSent: Monday, January 15, 2026 3:00 PM\nTo: team@corp.com\nSubject: Re: Sprint Planning\n\nPlease review the backlog.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('I agree with this plan.');
    expect(wasStripped).toBe(true);
  });

  it('should NOT strip From: that is not a reply header (no blank line before)', () => {
    const text = 'Contact me at:\nFrom: support@company.com\nThis is just a signature.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe(text);
    expect(wasStripped).toBe(false);
  });

  it('should strip at 3+ consecutive quoted lines', () => {
    const text = 'My response here.\n\n> First quoted line\n> Second quoted line\n> Third quoted line\n> Fourth quoted line';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('My response here.');
    expect(wasStripped).toBe(true);
  });

  it('should NOT strip fewer than 3 consecutive quoted lines', () => {
    const text = 'My response here.\n\n> Just one quoted line\n> And a second\nBack to normal text.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe(text);
    expect(wasStripped).toBe(false);
  });

  it('should handle multiline "On ... wrote:" pattern', () => {
    const text = 'Thanks!\n\nOn January 15, 2026, at 3:00 PM, Very Long Name Person <long@example.com> wrote:\n> old content';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('Thanks!');
    expect(wasStripped).toBe(true);
  });

  it('should prefer earliest match in deeply nested threads', () => {
    const text = 'Latest reply.\n\n________________________________\nFrom: Alice\n\n________________________________\nFrom: Bob (even older)';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('Latest reply.');
    expect(wasStripped).toBe(true);
  });
});

describe('extractLatestReplyHtml', () => {
  it('should return original HTML when no reply markers found', () => {
    const html = '<html><body><p>Simple email</p></body></html>';
    const { latestReply, wasStripped } = extractLatestReplyHtml(html);
    expect(latestReply).toBe(html);
    expect(wasStripped).toBe(false);
  });

  it('should handle null and empty input gracefully', () => {
    expect(extractLatestReplyHtml(null).latestReply).toBe('');
    expect(extractLatestReplyHtml('').latestReply).toBe('');
  });

  it('should strip at Outlook appendonsend div', () => {
    const html = '<html><body><p>My reply</p><div id="appendonsend"></div><hr><div><p>Quoted content</p></div></body></html>';
    const { latestReply, wasStripped } = extractLatestReplyHtml(html);
    expect(latestReply).toContain('My reply');
    expect(latestReply).not.toContain('Quoted content');
    expect(wasStripped).toBe(true);
  });

  it('should strip at Gmail gmail_quote div', () => {
    const html = '<div>My reply</div><div class="gmail_quote"><blockquote>Old thread</blockquote></div>';
    const { latestReply, wasStripped } = extractLatestReplyHtml(html);
    expect(latestReply).toContain('My reply');
    expect(latestReply).not.toContain('Old thread');
    expect(wasStripped).toBe(true);
  });

  it('should strip at blockquote with type=cite', () => {
    const html = '<p>New content</p><blockquote type="cite"><p>Quoted old stuff</p></blockquote>';
    const { latestReply, wasStripped } = extractLatestReplyHtml(html);
    expect(latestReply).toContain('New content');
    expect(latestReply).not.toContain('Quoted old stuff');
    expect(wasStripped).toBe(true);
  });
});

describe('extractLatestReply', () => {
  it('should dispatch to text extractor for Text content type', () => {
    const text = 'Reply\n\n________________________________\nOld content';
    const { latestReply, wasStripped } = extractLatestReply(text, 'Text');
    expect(latestReply).toBe('Reply');
    expect(wasStripped).toBe(true);
  });

  it('should dispatch to HTML extractor for HTML content type', () => {
    const html = '<p>Reply</p><div id="appendonsend"></div><p>Old</p>';
    const { latestReply, wasStripped } = extractLatestReply(html, 'HTML');
    expect(latestReply).toContain('Reply');
    expect(wasStripped).toBe(true);
  });

  it('should default to text extractor for unknown content type', () => {
    const text = 'Reply\n\n________________________________\nOld';
    const { latestReply } = extractLatestReply(text, undefined);
    expect(latestReply).toBe('Reply');
  });
});
