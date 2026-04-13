/**
 * Text format output — human-readable fixed-width tables.
 * All functions return strings (no console.log).
 */

// ── Utility functions ──

function truncate(str, maxLen) {
  if (!str) return '';
  if (str.length <= maxLen) return str;
  return str.substring(0, maxLen - 1) + '…';
}

function padColumns(columns) {
  return columns.map(col => {
    const text = col.text || '';
    if (text.length >= col.width) return text.substring(0, col.width);
    return text + ' '.repeat(col.width - text.length);
  }).join(' ');
}

function formatDate(isoString) {
  if (!isoString) return '';
  try {
    const d = new Date(isoString);
    const now = new Date();
    const isToday = d.toDateString() === now.toDateString();

    if (isToday) {
      return d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
    }

    return d.toLocaleDateString(undefined, { month: 'short', day: 'numeric', year: 'numeric' });
  } catch {
    return isoString;
  }
}

function formatDateTime(isoString) {
  if (!isoString) return '';
  try {
    const d = new Date(isoString);
    return d.toLocaleString(undefined, {
      weekday: 'short',
      month: 'short',
      day: 'numeric',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    });
  } catch {
    return isoString;
  }
}

function formatTime(isoString) {
  if (!isoString) return '';
  try {
    const d = new Date(isoString);
    return d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
  } catch {
    return isoString;
  }
}

// ── Entity renderers (return strings) ──

export function mailList(messages) {
  if (!messages || messages.length === 0) {
    return 'No messages found.';
  }

  const lines = [''];
  lines.push(padColumns([
    { text: '  ', width: 2 },
    { text: 'From', width: 30 },
    { text: 'Subject', width: 45 },
    { text: 'Date', width: 18 },
  ]));
  lines.push('─'.repeat(97));

  for (const msg of messages) {
    const readMarker = msg.isRead ? '  ' : '●';
    const flagMarker = msg.flag?.flagStatus === 'flagged' ? '⚑' : ' ';
    const from = truncate(msg.from?.emailAddress?.name || msg.from?.emailAddress?.address || '(unknown)', 28);
    const subject = truncate(msg.subject || '(no subject)', 43);
    const date = formatDate(msg.receivedDateTime);

    lines.push(padColumns([
      { text: `${readMarker}${flagMarker}`, width: 2 },
      { text: from, width: 30 },
      { text: subject, width: 45 },
      { text: date, width: 18 },
    ]));
  }

  lines.push('');
  lines.push(`${messages.length} message(s)`);
  return lines.join('\n');
}

export function mailDetail(message) {
  if (!message) {
    return 'Message not found.';
  }

  const lines = ['', '─'.repeat(60)];
  lines.push(`From:    ${message.from?.emailAddress?.name || ''} <${message.from?.emailAddress?.address || ''}>`);

  if (message.toRecipients?.length > 0) {
    const to = message.toRecipients.map(r => r.emailAddress?.address).join(', ');
    lines.push(`To:      ${to}`);
  }

  if (message.ccRecipients?.length > 0) {
    const cc = message.ccRecipients.map(r => r.emailAddress?.address).join(', ');
    lines.push(`Cc:      ${cc}`);
  }

  lines.push(`Subject: ${message.subject || '(no subject)'}`);
  lines.push(`Date:    ${formatDateTime(message.receivedDateTime)}`);
  lines.push(`Read:    ${message.isRead ? 'yes' : 'no'}`);

  if (message.importance && message.importance !== 'normal') {
    lines.push(`Priority: ${message.importance}`);
  }

  if (message.hasAttachments) {
    lines.push('Attachments: yes');
  }

  lines.push(`ID:      ${message.id}`);
  lines.push('─'.repeat(60));
  lines.push('');
  lines.push(message.body?.content || message.bodyPreview || '(empty body)');
  lines.push('');
  return lines.join('\n');
}

export function folderList(folders) {
  if (!folders || folders.length === 0) {
    return 'No folders found.';
  }

  const lines = [''];
  lines.push(padColumns([
    { text: 'Folder', width: 30 },
    { text: 'Unread', width: 8 },
    { text: 'Total', width: 8 },
    { text: 'ID', width: 40 },
  ]));
  lines.push('─'.repeat(88));

  for (const folder of folders) {
    lines.push(padColumns([
      { text: truncate(folder.displayName || '', 28), width: 30 },
      { text: String(folder.unreadItemCount || 0), width: 8 },
      { text: String(folder.totalItemCount || 0), width: 8 },
      { text: truncate(folder.id || '', 38), width: 40 },
    ]));
  }
  lines.push('');
  return lines.join('\n');
}

export function eventList(events, title = 'Events') {
  if (!events || events.length === 0) {
    return `\nNo events for "${title}".`;
  }

  const lines = [`\n📅 ${title}`, '─'.repeat(80)];

  for (const event of events) {
    const startTime = formatTime(event.start?.dateTime);
    const endTime = formatTime(event.end?.dateTime);
    const timeRange = event.isAllDay ? 'All day    ' : `${startTime}-${endTime}`;
    const location = event.location?.displayName ? ` @ ${event.location.displayName}` : '';
    const cancelled = event.isCancelled ? ' [CANCELLED]' : '';

    lines.push(`  ${timeRange}  ${event.subject || '(no subject)'}${location}${cancelled}`);
  }

  lines.push('─'.repeat(80));
  lines.push(`${events.length} event(s)\n`);
  return lines.join('\n');
}

export function eventDetail(event) {
  if (!event) {
    return 'Event not found.';
  }

  const lines = ['', '─'.repeat(60)];
  lines.push(`Subject:   ${event.subject || '(no subject)'}`);
  lines.push(`Start:     ${formatDateTime(event.start?.dateTime)}`);
  lines.push(`End:       ${formatDateTime(event.end?.dateTime)}`);

  if (event.location?.displayName) {
    lines.push(`Location:  ${event.location.displayName}`);
  }

  if (event.organizer?.emailAddress) {
    lines.push(`Organizer: ${event.organizer.emailAddress.name || ''} <${event.organizer.emailAddress.address}>`);
  }

  if (event.attendees?.length > 0) {
    lines.push('Attendees:');
    for (const a of event.attendees) {
      const status = a.status?.response || 'none';
      lines.push(`  ${a.emailAddress?.address} (${a.type}, ${status})`);
    }
  }

  lines.push(`Status:    ${event.showAs || 'unknown'}`);
  lines.push(`All Day:   ${event.isAllDay ? 'yes' : 'no'}`);
  lines.push(`ID:        ${event.id}`);
  lines.push('─'.repeat(60));

  if (event.body?.content) {
    lines.push('');
    lines.push(event.body.content);
  }
  lines.push('');
  return lines.join('\n');
}

export function calendarList(calendars) {
  if (!calendars || calendars.length === 0) {
    return 'No calendars found.';
  }

  const lines = [''];
  lines.push(padColumns([
    { text: 'Calendar', width: 35 },
    { text: 'Color', width: 15 },
    { text: 'Owner', width: 30 },
  ]));
  lines.push('─'.repeat(82));

  for (const cal of calendars) {
    lines.push(padColumns([
      { text: truncate(cal.name || '', 33), width: 35 },
      { text: cal.color || '', width: 15 },
      { text: truncate(cal.owner?.address || '', 28), width: 30 },
    ]));
  }
  lines.push('');
  return lines.join('\n');
}

export function contactList(contacts) {
  if (!contacts || contacts.length === 0) {
    return 'No contacts found.';
  }

  const lines = [''];
  lines.push(padColumns([
    { text: 'Name', width: 30 },
    { text: 'Email', width: 35 },
    { text: 'Company', width: 20 },
    { text: 'Source', width: 10 },
  ]));
  lines.push('─'.repeat(97));

  for (const contact of contacts) {
    const email = contact.emailAddresses?.[0]?.address || '';
    lines.push(padColumns([
      { text: truncate(contact.displayName || '', 28), width: 30 },
      { text: truncate(email, 33), width: 35 },
      { text: truncate(contact.companyName || '', 18), width: 20 },
      { text: contact.source || '', width: 10 },
    ]));
  }
  lines.push(`\n${contacts.length} contact(s)\n`);
  return lines.join('\n');
}

export function generic(data) {
  if (data === null || data === undefined) return '';
  if (typeof data === 'string') return data;
  return JSON.stringify(data, null, 2);
}

// ── Backward-compatible aliases ──
// These wrap the new return-string functions with console.log for existing callers.

export function formatOutput(data, options = {}) {
  if (options.json) {
    console.log(JSON.stringify(data, null, 2));
  } else {
    console.log(generic(data));
  }
}

export function formatMailList(messages) { console.log(mailList(messages)); }
export function formatMailDetail(message) { console.log(mailDetail(message)); }
export function formatFolderList(folders) { console.log(folderList(folders)); }
export function formatEventList(events, title) { console.log(eventList(events, title)); }
export function formatEventDetail(event) { console.log(eventDetail(event)); }
export function formatCalendarList(calendars) { console.log(calendarList(calendars)); }
export function formatContactList(contacts) { console.log(contactList(contacts)); }
