/**
 * Markdown format output — tables and structured content.
 *
 * ESCAPING STRATEGY: Markdown has two characters that break table rendering:
 *   1. Pipe "|" — used as column delimiters in markdown tables; escaped to "\|"
 *   2. Newlines — break table row boundaries; replaced with spaces
 *
 * Only these two characters need escaping because the output is primarily
 * table-based. Other markdown-significant characters (*, _, etc.) are left
 * as-is since they won't break table structure and may be intentional in
 * email subjects or event titles.
 *
 * C# PORT NOTE: Use a similar minimal escaping approach. Don't over-escape —
 * full markdown escaping would make email subjects unreadable.
 */

/**
 * Escape markdown table-breaking characters: pipe and newline.
 */
function escMd(str) {
  if (!str) return '';
  return str.replace(/\|/g, '\\|').replace(/\n/g, ' ');
}

function formatDate(isoString) {
  if (!isoString) return '';
  try {
    const d = new Date(isoString);
    return d.toISOString().replace('T', ' ').substring(0, 16);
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

export function mailList(messages) {
  if (!messages || messages.length === 0) return 'No messages found.';

  const lines = [
    '| | From | Subject | Date |',
    '|---|---|---|---|',
  ];

  for (const msg of messages) {
    const marker = msg.isRead ? '' : '●';
    const flag = msg.flag?.flagStatus === 'flagged' ? ' ⚑' : '';
    const from = escMd(msg.from?.emailAddress?.name || msg.from?.emailAddress?.address || '(unknown)');
    const subject = escMd(msg.subject || '(no subject)');
    const date = formatDate(msg.receivedDateTime);
    lines.push(`| ${marker}${flag} | ${from} | ${subject} | ${date} |`);
  }

  lines.push('', `*${messages.length} message(s)*`);
  return lines.join('\n');
}

export function mailDetail(message) {
  if (!message) return 'Message not found.';

  const lines = [];
  lines.push(`## ${escMd(message.subject || '(no subject)')}`);
  lines.push('');
  lines.push(`| Field | Value |`);
  lines.push(`|---|---|`);
  lines.push(`| **From** | ${escMd(message.from?.emailAddress?.name || '')} <${message.from?.emailAddress?.address || ''}> |`);

  if (message.toRecipients?.length > 0) {
    lines.push(`| **To** | ${message.toRecipients.map(r => escMd(r.emailAddress?.address)).join(', ')} |`);
  }
  if (message.ccRecipients?.length > 0) {
    lines.push(`| **Cc** | ${message.ccRecipients.map(r => escMd(r.emailAddress?.address)).join(', ')} |`);
  }

  lines.push(`| **Date** | ${formatDate(message.receivedDateTime)} |`);
  lines.push(`| **Read** | ${message.isRead ? 'Yes' : 'No'} |`);

  if (message.importance && message.importance !== 'normal') {
    lines.push(`| **Priority** | ${message.importance} |`);
  }
  if (message.hasAttachments) {
    lines.push(`| **Attachments** | Yes |`);
  }
  lines.push(`| **ID** | \`${message.id}\` |`);

  lines.push('');
  lines.push('---');
  lines.push('');
  lines.push(message.body?.content || message.bodyPreview || '*(empty body)*');
  return lines.join('\n');
}

export function folderList(folders) {
  if (!folders || folders.length === 0) return 'No folders found.';

  const lines = [
    '| Folder | Unread | Total | ID |',
    '|---|---|---|---|',
  ];

  for (const f of folders) {
    lines.push(`| ${escMd(f.displayName || '')} | ${f.unreadItemCount || 0} | ${f.totalItemCount || 0} | \`${f.id || ''}\` |`);
  }
  return lines.join('\n');
}

export function eventList(events, title = 'Events') {
  if (!events || events.length === 0) return `No events for "${title}".`;

  const lines = [`## 📅 ${title}`, ''];
  lines.push('| Time | Subject | Location |');
  lines.push('|---|---|---|');

  for (const event of events) {
    const start = formatTime(event.start?.dateTime);
    const end = formatTime(event.end?.dateTime);
    const time = event.isAllDay ? 'All day' : `${start}–${end}`;
    const subject = escMd(event.subject || '(no subject)');
    const location = escMd(event.location?.displayName || '');
    const cancelled = event.isCancelled ? ' ~~CANCELLED~~' : '';
    lines.push(`| ${time} | ${subject}${cancelled} | ${location} |`);
  }

  lines.push('', `*${events.length} event(s)*`);
  return lines.join('\n');
}

export function eventDetail(event) {
  if (!event) return 'Event not found.';

  const lines = [`## ${escMd(event.subject || '(no subject)')}`, ''];
  lines.push('| Field | Value |');
  lines.push('|---|---|');
  lines.push(`| **Start** | ${formatDate(event.start?.dateTime)} |`);
  lines.push(`| **End** | ${formatDate(event.end?.dateTime)} |`);

  if (event.location?.displayName) {
    lines.push(`| **Location** | ${escMd(event.location.displayName)} |`);
  }
  if (event.organizer?.emailAddress) {
    lines.push(`| **Organizer** | ${escMd(event.organizer.emailAddress.name || '')} <${event.organizer.emailAddress.address}> |`);
  }

  lines.push(`| **Status** | ${event.showAs || 'unknown'} |`);
  lines.push(`| **All Day** | ${event.isAllDay ? 'Yes' : 'No'} |`);
  lines.push(`| **ID** | \`${event.id}\` |`);

  if (event.attendees?.length > 0) {
    lines.push('', '### Attendees', '');
    lines.push('| Email | Type | Response |');
    lines.push('|---|---|---|');
    for (const a of event.attendees) {
      lines.push(`| ${escMd(a.emailAddress?.address)} | ${a.type} | ${a.status?.response || 'none'} |`);
    }
  }

  if (event.body?.content) {
    lines.push('', '---', '', event.body.content);
  }
  return lines.join('\n');
}

export function calendarList(calendars) {
  if (!calendars || calendars.length === 0) return 'No calendars found.';

  const lines = [
    '| Calendar | Color | Owner |',
    '|---|---|---|',
  ];

  for (const cal of calendars) {
    lines.push(`| ${escMd(cal.name || '')} | ${cal.color || ''} | ${escMd(cal.owner?.address || '')} |`);
  }
  return lines.join('\n');
}

export function contactList(contacts) {
  if (!contacts || contacts.length === 0) return 'No contacts found.';

  const lines = [
    '| Name | Email | Company | Source |',
    '|---|---|---|---|',
  ];

  for (const c of contacts) {
    const email = c.emailAddresses?.[0]?.address || '';
    lines.push(`| ${escMd(c.displayName || '')} | ${escMd(email)} | ${escMd(c.companyName || '')} | ${c.source || ''} |`);
  }
  lines.push('', `*${contacts.length} contact(s)*`);
  return lines.join('\n');
}

/**
 * Generic fallback — wraps non-string data in a fenced code block for readability.
 */
export function generic(data) {
  if (data === null || data === undefined) return '';
  if (typeof data === 'string') return data;
  return '```json\n' + JSON.stringify(data, null, 2) + '\n```';
}
