/**
 * Output formatter — human-readable tables and JSON.
 */

/**
 * Format and output any data structure.
 */
export function formatOutput(data, options = {}) {
  if (options.json) {
    console.log(JSON.stringify(data, null, 2));
  } else {
    console.log(data);
  }
}

/**
 * Format a list of email messages as a table.
 */
export function formatMailList(messages) {
  if (!messages || messages.length === 0) {
    console.log('No messages found.');
    return;
  }

  console.log('');
  const header = padColumns([
    { text: '  ', width: 2 },
    { text: 'From', width: 30 },
    { text: 'Subject', width: 45 },
    { text: 'Date', width: 18 },
  ]);
  console.log(header);
  console.log('─'.repeat(97));

  for (const msg of messages) {
    const readMarker = msg.isRead ? '  ' : '●';
    const flagMarker = msg.flag?.flagStatus === 'flagged' ? '⚑' : ' ';
    const from = truncate(msg.from?.emailAddress?.name || msg.from?.emailAddress?.address || '(unknown)', 28);
    const subject = truncate(msg.subject || '(no subject)', 43);
    const date = formatDate(msg.receivedDateTime);

    console.log(padColumns([
      { text: `${readMarker}${flagMarker}`, width: 2 },
      { text: from, width: 30 },
      { text: subject, width: 45 },
      { text: date, width: 18 },
    ]));
  }

  console.log('');
  console.log(`${messages.length} message(s)`);
}

/**
 * Format a single email message in detail.
 */
export function formatMailDetail(message) {
  if (!message) {
    console.log('Message not found.');
    return;
  }

  console.log('');
  console.log('─'.repeat(60));
  console.log(`From:    ${message.from?.emailAddress?.name || ''} <${message.from?.emailAddress?.address || ''}>`);

  if (message.toRecipients?.length > 0) {
    const to = message.toRecipients.map(r => r.emailAddress?.address).join(', ');
    console.log(`To:      ${to}`);
  }

  if (message.ccRecipients?.length > 0) {
    const cc = message.ccRecipients.map(r => r.emailAddress?.address).join(', ');
    console.log(`Cc:      ${cc}`);
  }

  console.log(`Subject: ${message.subject || '(no subject)'}`);
  console.log(`Date:    ${formatDateTime(message.receivedDateTime)}`);
  console.log(`Read:    ${message.isRead ? 'yes' : 'no'}`);

  if (message.importance && message.importance !== 'normal') {
    console.log(`Priority: ${message.importance}`);
  }

  if (message.hasAttachments) {
    console.log('Attachments: yes');
  }

  console.log(`ID:      ${message.id}`);
  console.log('─'.repeat(60));
  console.log('');
  console.log(message.body?.content || message.bodyPreview || '(empty body)');
  console.log('');
}

/**
 * Format a list of mail folders.
 */
export function formatFolderList(folders) {
  if (!folders || folders.length === 0) {
    console.log('No folders found.');
    return;
  }

  console.log('');
  const header = padColumns([
    { text: 'Folder', width: 30 },
    { text: 'Unread', width: 8 },
    { text: 'Total', width: 8 },
    { text: 'ID', width: 40 },
  ]);
  console.log(header);
  console.log('─'.repeat(88));

  for (const folder of folders) {
    console.log(padColumns([
      { text: truncate(folder.displayName || '', 28), width: 30 },
      { text: String(folder.unreadItemCount || 0), width: 8 },
      { text: String(folder.totalItemCount || 0), width: 8 },
      { text: truncate(folder.id || '', 38), width: 40 },
    ]));
  }
  console.log('');
}

/**
 * Format a list of calendar events.
 */
export function formatEventList(events, title = 'Events') {
  if (!events || events.length === 0) {
    console.log(`\nNo events for "${title}".`);
    return;
  }

  console.log(`\n📅 ${title}`);
  console.log('─'.repeat(80));

  for (const event of events) {
    const startTime = formatTime(event.start?.dateTime);
    const endTime = formatTime(event.end?.dateTime);
    const timeRange = event.isAllDay ? 'All day    ' : `${startTime}-${endTime}`;
    const location = event.location?.displayName ? ` @ ${event.location.displayName}` : '';
    const cancelled = event.isCancelled ? ' [CANCELLED]' : '';

    console.log(`  ${timeRange}  ${event.subject || '(no subject)'}${location}${cancelled}`);
  }

  console.log('─'.repeat(80));
  console.log(`${events.length} event(s)\n`);
}

/**
 * Format a single calendar event in detail.
 */
export function formatEventDetail(event) {
  if (!event) {
    console.log('Event not found.');
    return;
  }

  console.log('');
  console.log('─'.repeat(60));
  console.log(`Subject:   ${event.subject || '(no subject)'}`);
  console.log(`Start:     ${formatDateTime(event.start?.dateTime)}`);
  console.log(`End:       ${formatDateTime(event.end?.dateTime)}`);

  if (event.location?.displayName) {
    console.log(`Location:  ${event.location.displayName}`);
  }

  if (event.organizer?.emailAddress) {
    console.log(`Organizer: ${event.organizer.emailAddress.name || ''} <${event.organizer.emailAddress.address}>`);
  }

  if (event.attendees?.length > 0) {
    console.log('Attendees:');
    for (const a of event.attendees) {
      const status = a.status?.response || 'none';
      console.log(`  ${a.emailAddress?.address} (${a.type}, ${status})`);
    }
  }

  console.log(`Status:    ${event.showAs || 'unknown'}`);
  console.log(`All Day:   ${event.isAllDay ? 'yes' : 'no'}`);
  console.log(`ID:        ${event.id}`);
  console.log('─'.repeat(60));

  if (event.body?.content) {
    console.log('');
    console.log(event.body.content);
  }
  console.log('');
}

/**
 * Format a list of calendars.
 */
export function formatCalendarList(calendars) {
  if (!calendars || calendars.length === 0) {
    console.log('No calendars found.');
    return;
  }

  console.log('');
  const header = padColumns([
    { text: 'Calendar', width: 35 },
    { text: 'Color', width: 15 },
    { text: 'Owner', width: 30 },
  ]);
  console.log(header);
  console.log('─'.repeat(82));

  for (const cal of calendars) {
    console.log(padColumns([
      { text: truncate(cal.name || '', 33), width: 35 },
      { text: cal.color || '', width: 15 },
      { text: truncate(cal.owner?.address || '', 28), width: 30 },
    ]));
  }
  console.log('');
}

/**
 * Format a list of contacts.
 */
export function formatContactList(contacts) {
  if (!contacts || contacts.length === 0) {
    console.log('No contacts found.');
    return;
  }

  console.log('');
  const header = padColumns([
    { text: 'Name', width: 30 },
    { text: 'Email', width: 35 },
    { text: 'Company', width: 20 },
    { text: 'Source', width: 10 },
  ]);
  console.log(header);
  console.log('─'.repeat(97));

  for (const contact of contacts) {
    const email = contact.emailAddresses?.[0]?.address || '';
    console.log(padColumns([
      { text: truncate(contact.displayName || '', 28), width: 30 },
      { text: truncate(email, 33), width: 35 },
      { text: truncate(contact.companyName || '', 18), width: 20 },
      { text: contact.source || '', width: 10 },
    ]));
  }
  console.log(`\n${contacts.length} contact(s)\n`);
}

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
