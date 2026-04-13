/**
 * HTML format output — tables and structured content.
 *
 * ESCAPING STRATEGY: All user-supplied text is escaped via esc() which handles
 * the four HTML-significant characters: & < > ". This prevents XSS if the
 * output is ever served in a browser or embedded in a web page.
 *
 * IMPORTANT: The mail body content (message.body.content) is intentionally NOT
 * escaped in mailDetail because it may already be HTML from the Graph API. The
 * Graph API returns sanitized HTML, so we pass it through as-is. In contrast,
 * bodyPreview (plain text fallback) IS escaped.
 *
 * The table() and dl() helpers produce semantic HTML without inline styles —
 * consumers can apply their own CSS.
 *
 * C# PORT NOTE: Use System.Net.WebUtility.HtmlEncode() for the same escaping.
 */

/**
 * Escape HTML-significant characters to prevent injection.
 * Handles: & < > " (the four required for safe HTML attribute/content embedding).
 */
function esc(str) {
  if (!str) return '';
  return str.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function formatDate(isoString) {
  if (!isoString) return '';
  try {
    const d = new Date(isoString);
    return d.toISOString().replace('T', ' ').substring(0, 16);
  } catch {
    return esc(isoString);
  }
}

function formatTime(isoString) {
  if (!isoString) return '';
  try {
    const d = new Date(isoString);
    return d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' });
  } catch {
    return esc(isoString);
  }
}

/**
 * Build an HTML table from headers and row data.
 * NOTE: Cell values are expected to be pre-escaped by the caller — this allows
 * cells to contain HTML elements like <code>, <strong>, <s> when needed.
 */
function table(headers, rows) {
  const lines = ['<table>', '<thead><tr>'];
  for (const h of headers) lines.push(`  <th>${esc(h)}</th>`);
  lines.push('</tr></thead>', '<tbody>');
  for (const row of rows) {
    lines.push('<tr>');
    for (const cell of row) lines.push(`  <td>${cell}</td>`);
    lines.push('</tr>');
  }
  lines.push('</tbody>', '</table>');
  return lines.join('\n');
}

/**
 * Build an HTML definition list (<dl>) for key-value metadata display.
 * Terms are escaped; definitions may contain pre-escaped HTML.
 */
function dl(pairs) {
  const lines = ['<dl>'];
  for (const [term, def] of pairs) {
    lines.push(`  <dt>${esc(term)}</dt><dd>${def}</dd>`);
  }
  lines.push('</dl>');
  return lines.join('\n');
}

export function mailList(messages) {
  if (!messages || messages.length === 0) return '<p>No messages found.</p>';

  const rows = messages.map(msg => {
    const marker = msg.isRead ? '' : '<strong>●</strong>';
    const flag = msg.flag?.flagStatus === 'flagged' ? ' ⚑' : '';
    const from = esc(msg.from?.emailAddress?.name || msg.from?.emailAddress?.address || '(unknown)');
    const subject = esc(msg.subject || '(no subject)');
    const date = formatDate(msg.receivedDateTime);
    return [`${marker}${flag}`, from, subject, date];
  });

  return table(['', 'From', 'Subject', 'Date'], rows) + `\n<p>${messages.length} message(s)</p>`;
}

export function mailDetail(message) {
  if (!message) return '<p>Message not found.</p>';

  const pairs = [
    ['From', `${esc(message.from?.emailAddress?.name || '')} &lt;${esc(message.from?.emailAddress?.address || '')}&gt;`],
  ];

  if (message.toRecipients?.length > 0) {
    pairs.push(['To', message.toRecipients.map(r => esc(r.emailAddress?.address)).join(', ')]);
  }
  if (message.ccRecipients?.length > 0) {
    pairs.push(['Cc', message.ccRecipients.map(r => esc(r.emailAddress?.address)).join(', ')]);
  }

  pairs.push(['Subject', esc(message.subject || '(no subject)')]);
  pairs.push(['Date', formatDate(message.receivedDateTime)]);
  pairs.push(['Read', message.isRead ? 'Yes' : 'No']);

  if (message.importance && message.importance !== 'normal') {
    pairs.push(['Priority', esc(message.importance)]);
  }
  if (message.hasAttachments) {
    pairs.push(['Attachments', 'Yes']);
  }
  pairs.push(['ID', `<code>${esc(message.id)}</code>`]);

  const body = message.body?.content || esc(message.bodyPreview) || '<em>(empty body)</em>';
  return `<h2>${esc(message.subject || '(no subject)')}</h2>\n${dl(pairs)}\n<hr>\n<div class="body">${body}</div>`;
}

export function folderList(folders) {
  if (!folders || folders.length === 0) return '<p>No folders found.</p>';

  const rows = folders.map(f => [
    esc(f.displayName || ''),
    String(f.unreadItemCount || 0),
    String(f.totalItemCount || 0),
    `<code>${esc(f.id || '')}</code>`,
  ]);

  return table(['Folder', 'Unread', 'Total', 'ID'], rows);
}

export function eventList(events, title = 'Events') {
  if (!events || events.length === 0) return `<p>No events for "${esc(title)}".</p>`;

  const rows = events.map(event => {
    const start = formatTime(event.start?.dateTime);
    const end = formatTime(event.end?.dateTime);
    const time = event.isAllDay ? 'All day' : `${start}–${end}`;
    let subject = esc(event.subject || '(no subject)');
    if (event.isCancelled) subject = `<s>${subject}</s> [CANCELLED]`;
    const location = esc(event.location?.displayName || '');
    return [time, subject, location];
  });

  return `<h2>📅 ${esc(title)}</h2>\n${table(['Time', 'Subject', 'Location'], rows)}\n<p>${events.length} event(s)</p>`;
}

export function eventDetail(event) {
  if (!event) return '<p>Event not found.</p>';

  const pairs = [
    ['Subject', esc(event.subject || '(no subject)')],
    ['Start', formatDate(event.start?.dateTime)],
    ['End', formatDate(event.end?.dateTime)],
  ];

  if (event.location?.displayName) pairs.push(['Location', esc(event.location.displayName)]);
  if (event.organizer?.emailAddress) {
    pairs.push(['Organizer', `${esc(event.organizer.emailAddress.name || '')} &lt;${esc(event.organizer.emailAddress.address)}&gt;`]);
  }
  pairs.push(['Status', esc(event.showAs || 'unknown')]);
  pairs.push(['All Day', event.isAllDay ? 'Yes' : 'No']);
  pairs.push(['ID', `<code>${esc(event.id)}</code>`]);

  let attendeeHtml = '';
  if (event.attendees?.length > 0) {
    const rows = event.attendees.map(a => [
      esc(a.emailAddress?.address),
      esc(a.type),
      esc(a.status?.response || 'none'),
    ]);
    attendeeHtml = `\n<h3>Attendees</h3>\n${table(['Email', 'Type', 'Response'], rows)}`;
  }

  const body = event.body?.content ? `\n<hr>\n<div class="body">${event.body.content}</div>` : '';
  return `<h2>${esc(event.subject || '(no subject)')}</h2>\n${dl(pairs)}${attendeeHtml}${body}`;
}

export function calendarList(calendars) {
  if (!calendars || calendars.length === 0) return '<p>No calendars found.</p>';

  const rows = calendars.map(cal => [
    esc(cal.name || ''),
    esc(cal.color || ''),
    esc(cal.owner?.address || ''),
  ]);

  return table(['Calendar', 'Color', 'Owner'], rows);
}

export function contactList(contacts) {
  if (!contacts || contacts.length === 0) return '<p>No contacts found.</p>';

  const rows = contacts.map(c => [
    esc(c.displayName || ''),
    esc(c.emailAddresses?.[0]?.address || ''),
    esc(c.companyName || ''),
    esc(c.source || ''),
  ]);

  return table(['Name', 'Email', 'Company', 'Source'], rows) + `\n<p>${contacts.length} contact(s)</p>`;
}

export function generic(data) {
  if (data === null || data === undefined) return '';
  if (typeof data === 'string') return `<pre>${esc(data)}</pre>`;
  return `<pre><code>${esc(JSON.stringify(data, null, 2))}</code></pre>`;
}
