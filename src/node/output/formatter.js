/**
 * Text format output — human-readable fixed-width tables.
 *
 * FORMAT TYPE SYSTEM: The output layer uses a naming convention to match data
 * types to renderer functions. Each entity type (mailList, mailDetail, eventList,
 * etc.) has a corresponding function in each format renderer (text, markdown, html).
 * The render dispatcher (render.js) looks up the function by name on the renderer
 * module. If no matching function exists, it falls back to `generic`.
 *
 * All public functions return strings (not void) — they do NOT call console.log.
 * This enables the render dispatcher to route output to files, pipes, or stdout.
 *
 * BACKWARD COMPATIBILITY: The format* aliases at the bottom (formatMailList, etc.)
 * wrap the return-string functions with console.log for callers that haven't
 * migrated to the render dispatcher yet.
 *
 * C# PORT NOTE: Consider an interface IOutputFormatter with method per entity type
 * and a Strategy pattern for text/markdown/html selection.
 */

import { htmlToText, isHtml } from './html-to-text.js';

// ── Utility functions ──

/**
 * Truncate a string to maxLen, adding an ellipsis character if truncated.
 * Returns empty string for null/undefined to simplify caller code.
 */
function truncate(str, maxLen) {
  if (!str) return '';
  if (str.length <= maxLen) return str;
  return str.substring(0, maxLen - 1) + '…';
}

/**
 * Build a fixed-width row by padding/truncating each column to its declared width.
 * Columns are separated by a single space.
 */
function padColumns(columns) {
  return columns.map(col => {
    const text = col.text || '';
    if (text.length >= col.width) return text.substring(0, col.width);
    return text + ' '.repeat(col.width - text.length);
  }).join(' ');
}

/**
 * Smart date formatting: shows time-only for today's dates (saves column width),
 * full date for older messages. This matches how Outlook desktop displays dates.
 */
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

/**
 * Render a list of email messages as a fixed-width table.
 *
 * Column widths are tuned for ~120-char terminal width (the most common
 * default). The "#" column enables positional selection — users can type
 * the number with read/reply/forward commands instead of copy-pasting IDs.
 *
 * WHY readMarker + flagMarker: These two-character status indicators (●/⚑)
 * give the user at-a-glance inbox state without consuming much column width.
 * The ● unread marker matches Outlook's convention.
 */
export function mailList(messages) {
  if (!messages || messages.length === 0) {
    return 'No messages found.';
  }

  const lines = [''];
  lines.push(padColumns([
    { text: '#', width: 4 },
    { text: '  ', width: 2 },
    { text: 'From', width: 30 },
    { text: 'Subject', width: 55 },
    { text: 'Date', width: 16 },
  ]));
  lines.push('─'.repeat(112));

  for (let i = 0; i < messages.length; i++) {
    const msg = messages[i];
    const readMarker = msg.isRead ? '  ' : '●';
    const flagMarker = msg.flag?.flagStatus === 'flagged' ? '⚑' : ' ';
    const from = truncate(msg.from?.emailAddress?.name || msg.from?.emailAddress?.address || '(unknown)', 28);
    const subject = truncate(msg.subject || '(no subject)', 53);
    const date = formatDate(msg.receivedDateTime);

    lines.push(padColumns([
      { text: `${i + 1}`, width: 4 },
      { text: `${readMarker}${flagMarker}`, width: 2 },
      { text: from, width: 30 },
      { text: subject, width: 55 },
      { text: date, width: 16 },
    ]));
  }

  lines.push('');
  lines.push(`${messages.length} message(s) — use N with read, reply, forward, move, flag, mark-read, send`);
  return lines.join('\n');
}

/**
 * Render a single email message with full headers and body.
 *
 * The header block mimics traditional email clients (From/To/Cc/Subject/Date).
 * HTML bodies are converted to plain text via htmlToText() for readable CLI
 * output — the full HTML is preserved in JSON output format for agents that
 * need it.
 */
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

  // Show attachment details if fetched via --attachments flag
  if (message.attachmentList?.length > 0) {
    for (const att of message.attachmentList) {
      const size = att.size ? ` (${formatSize(att.size)})` : '';
      const inline = att.isInline ? ' [inline]' : '';
      lines.push(`  📎 ${att.name || 'unnamed'}${size}${inline}`);
    }
  }

  lines.push(`ID:      ${message.id}`);
  lines.push('─'.repeat(60));
  lines.push('');

  // Convert HTML body to readable text for CLI display
  const bodyContent = message.body?.content || message.bodyPreview || '(empty body)';
  const isBodyHtml = message.body?.contentType === 'HTML' || isHtml(bodyContent);
  lines.push(isBodyHtml ? htmlToText(bodyContent) : bodyContent);

  lines.push('');
  return lines.join('\n');
}

/**
 * Render a list of mail folders with unread/total counts.
 * The ID column is shown so users can reference custom folders by ID
 * (well-known names like "Inbox" work directly, but custom folders need IDs).
 */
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

/**
 * Render a list of calendar events in a compact time-range format.
 *
 * Events are displayed as "HH:MM-HH:MM Subject @ Location" — a format
 * optimized for scanning a day's schedule at a glance. All-day events
 * show "All day" instead of a time range.
 */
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

/** Render full event details including attendees and response status. */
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
    const eventBodyHtml = event.body?.contentType === 'HTML' || isHtml(event.body.content);
    lines.push(eventBodyHtml ? htmlToText(event.body.content) : event.body.content);
  }
  lines.push('');
  return lines.join('\n');
}

/** Render a list of calendar containers (not events). */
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

/**
 * Render a contact search results table.
 * The "Source" column shows whether each contact came from the personal
 * address book ("contacts") or the org directory/GAL ("people").
 * See graph/contacts.js for the dual-source search strategy.
 */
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

/** Format byte count as human-readable file size. */
function formatSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(1)} GB`;
}

/** Render attachment metadata table (name, size, MIME type, inline flag). */
export function attachmentList(attachments) {
  if (!attachments || attachments.length === 0) {
    return 'No attachments found.';
  }

  const lines = ['', 'Attachments:'];
  lines.push('─'.repeat(80));
  lines.push(padColumns([
    { text: 'Name', width: 35 },
    { text: 'Size', width: 12 },
    { text: 'Type', width: 25 },
    { text: 'Inline', width: 6 },
  ]));
  lines.push('─'.repeat(80));

  for (const att of attachments) {
    lines.push(padColumns([
      { text: truncate(att.name || 'unnamed', 33), width: 35 },
      { text: formatSize(att.size || 0), width: 12 },
      { text: truncate(att.contentType || '', 23), width: 25 },
      { text: att.isInline ? 'yes' : 'no', width: 6 },
    ]));
  }
  lines.push(`\n${attachments.length} attachment(s)\n`);
  return lines.join('\n');
}

/**
 * Fallback renderer for data types without a dedicated formatter.
 * Returns JSON pretty-print for objects, pass-through for strings.
 */
export function generic(data) {
  if (data === null || data === undefined) return '';
  if (typeof data === 'string') return data;
  return JSON.stringify(data, null, 2);
}

// ── Backward-compatible aliases ──
// These wrap the return-string functions with console.log for callers that
// haven't migrated to the render dispatcher (render.js output() function).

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
