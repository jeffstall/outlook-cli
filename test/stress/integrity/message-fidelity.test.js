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

describe.skipIf(SKIP)('message-fidelity: field preservation', () => {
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

  it('should maintain correct isRead pattern', () => {
    const messages = generateMessages(100);
    for (let i = 0; i < 100; i++) {
      expect(messages[i].isRead).toBe(i % 3 !== 0);
    }
  });

  it('should maintain correct hasAttachments pattern', () => {
    const messages = generateMessages(100);
    for (let i = 0; i < 100; i++) {
      expect(messages[i].hasAttachments).toBe(i % 5 === 0);
    }
  });

  it('should maintain correct importance pattern', () => {
    const messages = generateMessages(100);
    for (let i = 0; i < 100; i++) {
      expect(messages[i].importance).toBe(i % 10 === 0 ? 'high' : 'normal');
    }
  });

  it('should maintain correct flag pattern', () => {
    const messages = generateMessages(100);
    for (let i = 0; i < 100; i++) {
      expect(messages[i].flag.flagStatus).toBe(i % 7 === 0 ? 'flagged' : 'notFlagged');
    }
  });
});

describe.skipIf(SKIP)('message-fidelity: sorting stability', () => {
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

  it('should maintain stable sort by subject', () => {
    const messages = generateMessages(500);

    const sorted1 = [...messages].sort((a, b) => a.subject.localeCompare(b.subject));
    const sorted2 = [...messages].sort((a, b) => a.subject.localeCompare(b.subject));

    for (let i = 0; i < sorted1.length; i++) {
      expect(sorted1[i].id).toBe(sorted2[i].id);
    }
  });
});

describe.skipIf(SKIP)('event-fidelity: field preservation', () => {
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
