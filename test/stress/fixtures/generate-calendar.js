/**
 * Generate realistic mock calendar events for stress testing.
 * Each event has all Graph API fields that the formatter expects.
 */

const EVENT_SUBJECTS = [
  'Team standup', '1:1 with manager', 'Sprint planning',
  'Design review', 'All-hands meeting', 'Lunch break',
  'Client call', 'Code review session',
];

function randomEventSubject() {
  return EVENT_SUBJECTS[Math.floor(Math.random() * EVENT_SUBJECTS.length)];
}

export function generateEvents(count, options = {}) {
  const events = [];
  const baseDate = options.baseDate ? new Date(options.baseDate) : new Date();
  const timezone = options.timezone || 'America/New_York';

  for (let i = 0; i < count; i++) {
    const startDate = new Date(baseDate.getTime() + i * 3600_000); // 1 hour apart
    const endDate = new Date(startDate.getTime() + (options.durationMinutes || 60) * 60_000);

    events.push({
      id: `event-${i}-${Date.now()}`,
      subject: options.subject || `${randomEventSubject()} (${i})`,
      start: { dateTime: startDate.toISOString(), timeZone: timezone },
      end: { dateTime: endDate.toISOString(), timeZone: timezone },
      location: { displayName: i % 3 === 0 ? `Room ${100 + i}` : '' },
      organizer: {
        emailAddress: { name: `Organizer ${i % 5}`, address: `org${i % 5}@test.com` },
      },
      attendees: [
        { emailAddress: { name: 'Attendee A', address: 'a@test.com' }, type: 'required' },
        ...(i % 2 === 0 ? [{ emailAddress: { name: 'Attendee B', address: 'b@test.com' }, type: 'optional' }] : []),
      ],
      isAllDay: i % 20 === 0,
      isCancelled: i % 50 === 0,
      showAs: i % 5 === 0 ? 'tentative' : 'busy',
      importance: i % 15 === 0 ? 'high' : 'normal',
    });
  }
  return events;
}

/**
 * Generate an all-day event.
 */
export function generateAllDayEvent(index = 0) {
  const date = new Date();
  date.setHours(0, 0, 0, 0);
  const nextDay = new Date(date.getTime() + 86400_000);

  return {
    id: `allday-${index}-${Date.now()}`,
    subject: `All-day event ${index}`,
    start: { dateTime: date.toISOString(), timeZone: 'UTC' },
    end: { dateTime: nextDay.toISOString(), timeZone: 'UTC' },
    location: { displayName: '' },
    organizer: { emailAddress: { name: 'Organizer', address: 'org@test.com' } },
    attendees: [],
    isAllDay: true,
    isCancelled: false,
    showAs: 'free',
    importance: 'normal',
  };
}
