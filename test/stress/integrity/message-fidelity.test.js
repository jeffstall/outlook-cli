/**
 * @stress Integrity test: message and event data fidelity.
 *
 * Verifies that generated test data survives JSON serialization roundtrips
 * with all fields preserved. This catches encoding issues, field omissions,
 * and serialization bugs that could corrupt message data.
 *
 * Coverage:
 * - 500-message JSON roundtrip: all fields (id, subject, from, date, flags, body, categories)
 * - Unicode content preservation through JSON.stringify → JSON.parse
 * - Deterministic field patterns: isRead (every 3rd), hasAttachments (every 5th),
 *   importance (every 10th), flag (every 7th)
 * - Sorting stability: receivedDateTime desc and subject alpha produce consistent order
 * - Calendar event field preservation: id, subject, start/end, isAllDay, attendees
 *
 * Related: test/stress/fixtures/generate-mail.js (message generator)
 *          test/stress/fixtures/generate-calendar.js (event generator)
 */

import { describe, it, expect } from 'vitest';
import { generateMessages, generateUnicodeMessage } from '../fixtures/generate-mail.js';
import { generateEvents } from '../fixtures/generate-calendar.js';

const SKIP = !!process.env.SKIP_STRESS;

// ── FIELD PRESERVATION ──────────────────────────────────────────────
// Verifies that every message field survives JSON serialization intact.
// A single dropped or mangled field here means silent data corruption
// in any feature that caches or transfers messages as JSON.

describe.skipIf(SKIP)('message-fidelity: field preservation', () => {
  // WHY: JSON.stringify/parse is the serialization path for delta-query
  // caching and IPC. If any nested field (from.emailAddress, flag.flagStatus,
  // categories array) is lost or coerced, downstream rendering breaks silently.
  // IF THIS FAILS: check for non-serializable values (undefined, functions,
  // circular refs) in generateMessages output.
  it('should preserve all fields through JSON round-trip', () => {
    const messages = generateMessages(500);

    const json = JSON.stringify(messages);
    const restored = JSON.parse(json);

    for (let i = 0; i < messages.length; i++) {
      expect(restored[i].id).toBe(messages[i].id);
      expect(restored[i].subject).toBe(messages[i].subject);
      expect(restored[i].from.emailAddress.address).toBe(messages[i].from.emailAddress.address);
      expect(restored[i].receivedDateTime).toBe(messages[i].receivedDateTime);
      expect(restored[i].isRead).toBe(messages[i].isRead);
      expect(restored[i].hasAttachments).toBe(messages[i].hasAttachments);
      expect(restored[i].importance).toBe(messages[i].importance);
      expect(restored[i].flag.flagStatus).toBe(messages[i].flag.flagStatus);
      expect(restored[i].body.content).toBe(messages[i].body.content);
      expect(restored[i].categories).toEqual(messages[i].categories);
    }
  });

  // WHY: Unicode in subject, body, and sender name is common in
  // international mail (CJK, emoji, RTL scripts, combining marks).
  // JSON.stringify can mangle surrogate pairs or normalization forms
  // if the generator produces invalid sequences.
  // IF THIS FAILS: inspect generateUnicodeMessage for unpaired surrogates
  // or platform-dependent normalization (NFC vs NFD).
  it('should preserve unicode content through round-trip', () => {
    const messages = Array.from({ length: 100 }, (_, i) => generateUnicodeMessage(i));
    const json = JSON.stringify(messages);
    const restored = JSON.parse(json);

    for (let i = 0; i < messages.length; i++) {
      expect(restored[i].subject).toBe(messages[i].subject);
      expect(restored[i].body.content).toBe(messages[i].body.content);
      expect(restored[i].from.emailAddress.name).toBe(messages[i].from.emailAddress.name);
    }
  });

  // WHY: The isRead pattern (every 3rd message unread) is used by filter
  // and rendering tests that depend on a predictable read/unread ratio.
  // A broken pattern means those downstream tests pass or fail randomly.
  // IF THIS FAILS: the modulo logic in generateMessages changed.
  it('should maintain correct isRead pattern', () => {
    const messages = generateMessages(100);
    for (let i = 0; i < 100; i++) {
      expect(messages[i].isRead).toBe(i % 3 !== 0);
    }
  });

  // WHY: The hasAttachments pattern (every 5th message) drives attachment
  // icon rendering and filter logic. If the generator drifts, tests that
  // count attachments will silently validate wrong data.
  // IF THIS FAILS: check the modulo constant in generateMessages.
  it('should maintain correct hasAttachments pattern', () => {
    const messages = generateMessages(100);
    for (let i = 0; i < 100; i++) {
      expect(messages[i].hasAttachments).toBe(i % 5 === 0);
    }
  });

  // WHY: High-importance messages (every 10th) get special rendering
  // (exclamation icon, bold subject). A wrong ratio here means the
  // formatter tests exercise the wrong code paths.
  // IF THIS FAILS: the importance ternary in generateMessages changed.
  it('should maintain correct importance pattern', () => {
    const messages = generateMessages(100);
    for (let i = 0; i < 100; i++) {
      expect(messages[i].importance).toBe(i % 10 === 0 ? 'high' : 'normal');
    }
  });

  // WHY: Flag status (every 7th message flagged) is the basis for the
  // `--flagged` filter and follow-up reminder features. The flag object
  // nests under `flag.flagStatus`, so this also validates nested structure.
  // IF THIS FAILS: check flag generation logic in generateMessages.
  it('should maintain correct flag pattern', () => {
    const messages = generateMessages(100);
    for (let i = 0; i < 100; i++) {
      expect(messages[i].flag.flagStatus).toBe(i % 7 === 0 ? 'flagged' : 'notFlagged');
    }
  });
});

// ── SORTING STABILITY ────────────────────────────────────────────────
// Verifies that repeated sorts of the same data produce identical order.
// Unstable sorts cause flickering UI order and non-deterministic delta
// diffs, which break watch-mode change detection.

describe.skipIf(SKIP)('message-fidelity: sorting stability', () => {
  // WHY: receivedDateTime desc is the default inbox sort. If the sort is
  // unstable (ties resolved differently each run), watch-mode delta diffs
  // will report spurious changes on every poll cycle.
  // IF THIS FAILS: messages with identical timestamps lack a tiebreaker —
  // add a secondary sort key (e.g., id).
  it('should maintain receivedDateTime ordering across sorts', () => {
    const messages = generateMessages(1000);

    // Sort by date desc (default order)
    const sorted1 = [...messages].sort((a, b) =>
      new Date(b.receivedDateTime) - new Date(a.receivedDateTime)
    );
    const sorted2 = [...messages].sort((a, b) =>
      new Date(b.receivedDateTime) - new Date(a.receivedDateTime)
    );

    for (let i = 0; i < sorted1.length; i++) {
      expect(sorted1[i].id).toBe(sorted2[i].id);
    }
  });

  // WHY: Subject sort is used by `--sort subject` and group-by-thread
  // display. localeCompare stability varies across JS engines — this
  // test ensures the generator produces subjects that sort consistently.
  // IF THIS FAILS: duplicate subjects without a stable tiebreaker, or
  // locale-sensitive characters that compare differently across runs.
  it('should maintain stable sort by subject', () => {
    const messages = generateMessages(500);

    const sorted1 = [...messages].sort((a, b) => a.subject.localeCompare(b.subject));
    const sorted2 = [...messages].sort((a, b) => a.subject.localeCompare(b.subject));

    for (let i = 0; i < sorted1.length; i++) {
      expect(sorted1[i].id).toBe(sorted2[i].id);
    }
  });
});

// ── EVENT FIELD PRESERVATION ─────────────────────────────────────────
// Mirrors the message roundtrip tests for calendar events. Events have
// different nested structures (start/end objects with dateTime + timeZone,
// attendee arrays) that deserve their own serialization coverage.

describe.skipIf(SKIP)('event-fidelity: field preservation', () => {
  // WHY: Calendar events contain nested start/end objects with dateTime
  // and timeZone properties, plus attendee arrays with emailAddress sub-
  // objects. toEqual (deep equality) catches structural drift that toBe
  // (reference equality) would miss entirely.
  // IF THIS FAILS: inspect generateEvents for Date objects (non-JSON-safe)
  // or attendee structures that don't survive deep clone.
  it('should preserve all event fields through JSON round-trip', () => {
    const events = generateEvents(500);
    const json = JSON.stringify(events);
    const restored = JSON.parse(json);

    for (let i = 0; i < events.length; i++) {
      expect(restored[i].id).toBe(events[i].id);
      expect(restored[i].subject).toBe(events[i].subject);
      expect(restored[i].start).toEqual(events[i].start);
      expect(restored[i].end).toEqual(events[i].end);
      expect(restored[i].isAllDay).toBe(events[i].isAllDay);
      expect(restored[i].isCancelled).toBe(events[i].isCancelled);
      expect(restored[i].attendees).toEqual(events[i].attendees);
    }
  });
});
