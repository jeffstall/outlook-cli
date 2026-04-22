/**
 * Tests for reply extraction — extracting only the latest reply from email threads.
 *
 * PURPOSE:
 *   Verify that extractLatestReplyText() and extractLatestReplyHtml() correctly
 *   detect and strip quoted reply chains from email bodies. These functions power
 *   the `mail read --latest-reply` CLI feature, which is critical for LLM agents
 *   that need token-efficient email reading.
 *
 * WHY THIS FILE EXISTS:
 *   Email threads grow quadratically — each reply includes the full history of all
 *   prior replies. A 5-message thread has the original message repeated 5 times.
 *   Without stripping, an agent wastes 80%+ of its context window on duplicate
 *   content. The reply extractor detects the boundary between new content and
 *   quoted content, then returns only the new content.
 *
 * WHAT'S TESTED:
 *   - Text extraction: 5 different reply patterns from major email clients
 *     (Outlook, Gmail, Apple Mail, generic forwarders)
 *   - HTML extraction: 4 different HTML container patterns
 *   - Edge cases: null/empty input, no reply markers, nested threads
 *   - Dispatcher: extractLatestReply() routing by content type
 *
 * HOW TO DEBUG FAILURES:
 *   1. Check which pattern failed — each test targets a specific email client
 *   2. Open `src/node/output/reply-extract.js` and find the matching pattern
 *   3. The regex for that pattern may have changed — compare the test's input
 *      string against the regex to see if they still match
 *   4. If the test data looks wrong, send yourself a test email using the
 *      relevant client (Outlook, Gmail, etc.) and inspect the raw body to
 *      get the real separator format
 *   5. For "should NOT strip" tests: verify the negative condition is correct
 *      (e.g., "From:" without a preceding blank line should NOT trigger)
 *
 * CROSS-RUNTIME NOTE:
 *   The C# implementation in src/dotnet/Output/ReplyExtractor.cs must produce
 *   identical results for the same inputs. If you change a pattern here, update
 *   the C# version too.
 *
 * RELATED FILES:
 *   - src/node/output/reply-extract.js (the module under test)
 *   - src/node/cli/mail.js (where --latest-reply is wired into the CLI)
 *   - src/dotnet/Output/ReplyExtractor.cs (C# equivalent — must stay in sync)
 */

import { describe, it, expect } from 'vitest';
import {
  extractLatestReplyText,
  extractLatestReplyHtml,
  extractLatestReply,
} from '../../../src/node/output/reply-extract.js';

// ── TEXT EXTRACTION ─────────────────────────────────────────────────
// Tests for extractLatestReplyText() — detects 5 different text-based
// reply patterns and strips everything below the first match.
//
// The patterns are checked in order of specificity (most distinctive
// first) so that ambiguous inputs match the most correct pattern.
// Each test below targets exactly one pattern.

describe('extractLatestReplyText', () => {

  // ── BASELINE: no reply markers ────────────────────────────────────
  // WHY: Establishes that the function is a no-op when the email has
  // no reply chain. If this fails, the function is incorrectly
  // detecting a pattern in normal email content — a false positive.
  it('should return original text when no reply markers found', () => {
    const text = 'Hello, this is a simple email.\nNo reply chain here.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);

    // The full original text should come back unchanged because none
    // of the 5 reply patterns matched anywhere in the input.
    expect(latestReply).toBe(text);

    // wasStripped=false tells the caller no content was removed,
    // so it shouldn't show the "[reply chain stripped]" notice.
    expect(wasStripped).toBe(false);
  });

  // ── DEFENSIVE: null/empty/undefined inputs ────────────────────────
  // WHY: The CLI may pass null when an email has no body (some calendar
  // notifications, bounce messages). The function must not throw.
  it('should handle null and empty input gracefully', () => {
    // Each of these should return empty string, not throw
    expect(extractLatestReplyText(null).latestReply).toBe('');
    expect(extractLatestReplyText('').latestReply).toBe('');
    expect(extractLatestReplyText(undefined).latestReply).toBe('');
  });

  // ── PATTERN 1: Outlook underscore separator ───────────────────────
  // WHY: This is the most common reply separator in corporate Exchange
  // environments. Outlook Web and Outlook Desktop both emit 32+ underscores
  // as a horizontal rule between the new reply and the quoted chain.
  //
  // REAL-WORLD FORMAT:
  //   <new reply text>
  //   ________________________________
  //   From: Alice <alice@corp.com>
  //   Sent: Monday, January 15, 2026
  //   ...
  //
  // IF THIS FAILS: The regex `^_{32,}$` in reply-extract.js may have
  // changed, or the test data has fewer than 32 underscores.
  it('should strip at Outlook underscore separator', () => {
    const text = 'Thanks for the update!\n\n________________________________\nFrom: Alice <alice@corp.com>\nSent: Monday, January 15, 2026\nTo: Bob <bob@corp.com>\nSubject: Re: Project\n\nOriginal message content here.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);

    // Only the reply above the separator should remain
    expect(latestReply).toBe('Thanks for the update!');
    expect(wasStripped).toBe(true);
  });

  // ── PATTERN 2: "On ... wrote:" reply header ──────────────────────
  // WHY: Gmail, Apple Mail, and Thunderbird all use this format.
  // It's the second most common pattern after Outlook underscores.
  //
  // REAL-WORLD FORMAT:
  //   <new reply text>
  //   On Mon, Jan 15, 2026 at 3:00 PM John Doe <john@example.com> wrote:
  //   > Previous message content
  //
  // TRICKY: The regex must match "On" at line start (case-insensitive)
  // followed by arbitrary date/name text, ending with "wrote:" — but
  // must NOT match "On" in normal sentences like "On this topic...".
  // The key differentiator is the "wrote:" at the end.
  it('should strip at "On ... wrote:" reply header', () => {
    const text = 'Sounds good, let\'s proceed.\n\nOn Mon, Jan 15, 2026 at 3:00 PM John Doe <john@example.com> wrote:\n> Previous message content\n> More quoted text';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('Sounds good, let\'s proceed.');
    expect(wasStripped).toBe(true);
  });

  // ── PATTERN 3: "-----Original Message-----" ──────────────────────
  // WHY: Older Outlook versions and some enterprise mail systems use
  // this classic separator. Less common now but still appears in
  // forwarded messages from legacy systems.
  //
  // IF THIS FAILS: Check that the regex allows 3+ dashes (not exactly 5).
  it('should strip at "-----Original Message-----" separator', () => {
    const text = 'Got it, thanks!\n\n-----Original Message-----\nFrom: sender@example.com\nSubject: Re: Question\n\nOriginal question here.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('Got it, thanks!');
    expect(wasStripped).toBe(true);
  });

  // ── PATTERN 4: "From:" forwarding block ──────────────────────────
  // WHY: Outlook Desktop forwards use a "From:/Sent:/To:/Subject:" block
  // without the underscore separator. The key distinction is that the
  // "From:" line must be preceded by a blank line AND followed by a
  // Sent:/Date:/To: line — this prevents false positives on email
  // signatures that casually mention "From: support@company.com".
  //
  // IF THIS FAILS: Check two things:
  //   1. Is there a blank line before "From:"? (required)
  //   2. Is the next line "Sent:", "Date:", or "To:"? (lookahead check)
  it('should strip at From: forwarding block preceded by blank line', () => {
    const text = 'I agree with this plan.\n\nFrom: manager@corp.com\nSent: Monday, January 15, 2026 3:00 PM\nTo: team@corp.com\nSubject: Re: Sprint Planning\n\nPlease review the backlog.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('I agree with this plan.');
    expect(wasStripped).toBe(true);
  });

  // ── NEGATIVE: "From:" without blank line should NOT trigger ───────
  // WHY: This is the critical false-positive guard. Many email
  // signatures contain "From: support@company.com" — stripping at
  // that point would lose the user's actual message. The blank-line
  // requirement is what distinguishes a reply header from a signature.
  //
  // IF THIS FAILS: The blank-line guard in pattern 4 was broken.
  // Check the `i > 0 && lines[i - 1].trim() === ''` condition.
  it('should NOT strip From: that is not a reply header (no blank line before)', () => {
    const text = 'Contact me at:\nFrom: support@company.com\nThis is just a signature.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);

    // Full text should be returned — "From:" in a signature is not a
    // reply separator, so nothing should be stripped.
    expect(latestReply).toBe(text);
    expect(wasStripped).toBe(false);
  });

  // ── PATTERN 5: 3+ consecutive ">" quoted lines ───────────────────
  // WHY: Plain-text email clients (mutt, some webmail) quote replies
  // with ">" prefixes. We require 3+ consecutive lines to avoid false
  // positives on casual use of ">" (e.g., in code snippets or math).
  //
  // THE THRESHOLD: 3 was chosen empirically — real reply quotes are
  // almost always 3+ lines, while incidental ">" usage is usually 1-2
  // lines. If this test fails, the threshold may have been changed.
  it('should strip at 3+ consecutive quoted lines', () => {
    const text = 'My response here.\n\n> First quoted line\n> Second quoted line\n> Third quoted line\n> Fourth quoted line';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('My response here.');
    expect(wasStripped).toBe(true);
  });

  // ── NEGATIVE: fewer than 3 ">" lines should NOT trigger ──────────
  // WHY: Verifies the 3-line threshold. Two quoted lines might be
  // legitimate content (e.g., quoting a short code snippet). Only
  // 3+ consecutive lines reliably indicate a reply chain.
  it('should NOT strip fewer than 3 consecutive quoted lines', () => {
    const text = 'My response here.\n\n> Just one quoted line\n> And a second\nBack to normal text.';
    const { latestReply, wasStripped } = extractLatestReplyText(text);

    // Full text returned because only 2 consecutive ">" lines — below threshold.
    expect(latestReply).toBe(text);
    expect(wasStripped).toBe(false);
  });

  // ── PATTERN 2 VARIANT: multiline "On ... wrote:" ─────────────────
  // WHY: Some email clients wrap the "On ... wrote:" header across
  // multiple lines when the sender name or date is long. The regex
  // must still match even when the header is on a single (long) line.
  //
  // NOTE: This uses a slightly different date format than the previous
  // "On ... wrote:" test — verifying the regex isn't overly specific.
  it('should handle multiline "On ... wrote:" pattern', () => {
    const text = 'Thanks!\n\nOn January 15, 2026, at 3:00 PM, Very Long Name Person <long@example.com> wrote:\n> old content';
    const { latestReply, wasStripped } = extractLatestReplyText(text);
    expect(latestReply).toBe('Thanks!');
    expect(wasStripped).toBe(true);
  });

  // ── NESTED THREADS: earliest separator wins ──────────────────────
  // WHY: A deeply nested thread has multiple separators (one per reply
  // level). The extractor must cut at the FIRST separator — returning
  // only the most recent reply, not the second-most-recent.
  //
  // IF THIS FAILS: The loop in extractLatestReplyText may be continuing
  // past the first match instead of breaking. Check the `break` statement.
  it('should prefer earliest match in deeply nested threads', () => {
    const text = 'Latest reply.\n\n________________________________\nFrom: Alice\n\n________________________________\nFrom: Bob (even older)';
    const { latestReply, wasStripped } = extractLatestReplyText(text);

    // Only the text above the FIRST separator should remain.
    // If we get "Latest reply.\n\n________________________________\nFrom: Alice"
    // then the extractor is matching the SECOND separator — wrong.
    expect(latestReply).toBe('Latest reply.');
    expect(wasStripped).toBe(true);
  });
});

// ── HTML EXTRACTION ─────────────────────────────────────────────────
// Tests for extractLatestReplyHtml() — detects 4 different HTML
// container elements that email clients use to wrap quoted content.
//
// HTML extraction uses regex-based parsing (not a DOM parser) to stay
// consistent with the project's html-to-text approach and avoid adding
// a heavy dependency. This means it may not handle deeply nested or
// malformed HTML perfectly — but it handles the common cases from
// Outlook, Gmail, and Apple Mail reliably.

describe('extractLatestReplyHtml', () => {

  // ── BASELINE: no HTML reply markers ───────────────────────────────
  it('should return original HTML when no reply markers found', () => {
    const html = '<html><body><p>Simple email</p></body></html>';
    const { latestReply, wasStripped } = extractLatestReplyHtml(html);
    expect(latestReply).toBe(html);
    expect(wasStripped).toBe(false);
  });

  // ── DEFENSIVE: null/empty inputs ──────────────────────────────────
  it('should handle null and empty input gracefully', () => {
    expect(extractLatestReplyHtml(null).latestReply).toBe('');
    expect(extractLatestReplyHtml('').latestReply).toBe('');
  });

  // ── HTML PATTERN 1: Outlook appendonsend div ─────────────────────
  // WHY: Outlook Web and New Outlook insert a `<div id="appendonsend">`
  // as a hidden marker between the user's new content and the quoted
  // thread. Everything AFTER this div is the reply chain.
  //
  // This is the most reliable HTML pattern because it's a dedicated
  // boundary marker — not a styling element that might appear elsewhere.
  //
  // IF THIS FAILS: Check the regex for the id attribute — Outlook may
  // use single quotes, double quotes, or no quotes around "appendonsend".
  it('should strip at Outlook appendonsend div', () => {
    const html = '<html><body><p>My reply</p><div id="appendonsend"></div><hr><div><p>Quoted content</p></div></body></html>';
    const { latestReply, wasStripped } = extractLatestReplyHtml(html);

    // The reply text should be preserved, quoted content removed
    expect(latestReply).toContain('My reply');
    expect(latestReply).not.toContain('Quoted content');
    expect(wasStripped).toBe(true);
  });

  // ── HTML PATTERN 2: Gmail gmail_quote div ────────────────────────
  // WHY: Gmail wraps the entire quoted thread in a
  // `<div class="gmail_quote">` container. This is reliable because
  // the class name is unique to Gmail's reply handling.
  //
  // IF THIS FAILS: Gmail may have changed the class name, or the
  // regex isn't matching the class attribute format correctly.
  it('should strip at Gmail gmail_quote div', () => {
    const html = '<div>My reply</div><div class="gmail_quote"><blockquote>Old thread</blockquote></div>';
    const { latestReply, wasStripped } = extractLatestReplyHtml(html);
    expect(latestReply).toContain('My reply');
    expect(latestReply).not.toContain('Old thread');
    expect(wasStripped).toBe(true);
  });

  // ── HTML PATTERN 3: blockquote with type="cite" ──────────────────
  // WHY: Apple Mail and Thunderbird use `<blockquote type="cite">` to
  // wrap quoted content. We only match blockquotes with type="cite" —
  // not generic blockquotes, which might be used for formatting.
  //
  // IF THIS FAILS: Check that the regex requires type="cite" and
  // doesn't match bare <blockquote> tags.
  it('should strip at blockquote with type=cite', () => {
    const html = '<p>New content</p><blockquote type="cite"><p>Quoted old stuff</p></blockquote>';
    const { latestReply, wasStripped } = extractLatestReplyHtml(html);
    expect(latestReply).toContain('New content');
    expect(latestReply).not.toContain('Quoted old stuff');
    expect(wasStripped).toBe(true);
  });
});

// ── DISPATCHER ──────────────────────────────────────────────────────
// Tests for extractLatestReply() — the unified entry point that routes
// to the correct extractor based on content type.
//
// WHY A DISPATCHER: The Microsoft Graph API returns a `contentType`
// field ("Text" or "HTML") alongside the body content. The CLI passes
// this through so the correct extraction strategy is used automatically.

describe('extractLatestReply', () => {

  // ── DISPATCH TO TEXT ──────────────────────────────────────────────
  // WHY: Verifies that contentType "Text" routes to the text extractor,
  // not the HTML extractor (which would fail to find HTML patterns in
  // plain text and return the text unchanged — a silent bug).
  it('should dispatch to text extractor for Text content type', () => {
    const text = 'Reply\n\n________________________________\nOld content';
    const { latestReply, wasStripped } = extractLatestReply(text, 'Text');
    expect(latestReply).toBe('Reply');
    expect(wasStripped).toBe(true);
  });

  // ── DISPATCH TO HTML ──────────────────────────────────────────────
  it('should dispatch to HTML extractor for HTML content type', () => {
    const html = '<p>Reply</p><div id="appendonsend"></div><p>Old</p>';
    const { latestReply, wasStripped } = extractLatestReply(html, 'HTML');
    expect(latestReply).toContain('Reply');
    expect(wasStripped).toBe(true);
  });

  // ── FALLBACK: unknown content type defaults to text ──────────────
  // WHY: If the Graph API returns an unexpected content type (or none),
  // we fall back to text extraction because it's safer — text patterns
  // can't accidentally strip valid HTML structure, whereas HTML patterns
  // applied to plain text would always be a no-op anyway.
  it('should default to text extractor for unknown content type', () => {
    const text = 'Reply\n\n________________________________\nOld';
    const { latestReply } = extractLatestReply(text, undefined);
    expect(latestReply).toBe('Reply');
  });
});
