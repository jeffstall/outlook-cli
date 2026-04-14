/**
 * Generate realistic mock email messages for stress testing.
 * Each message has all Graph API fields that the formatter expects.
 */

const SUBJECTS = [
  'Meeting notes', 'RE: Project update', 'FW: Action required',
  'Weekly report', 'Invitation: Team sync', 'Your order confirmation',
  'RE: RE: Budget review', 'Action needed: Review PR #42',
];

function randomSubject() {
  return SUBJECTS[Math.floor(Math.random() * SUBJECTS.length)];
}

export function generateMessages(count, options = {}) {
  const messages = [];
  for (let i = 0; i < count; i++) {
    messages.push({
      id: `msg-${i}-${Date.now()}`,
      subject: options.subject || `Test message ${i} — ${randomSubject()}`,
      from: { emailAddress: { name: `Sender ${i}`, address: `sender${i}@test.com` } },
      toRecipients: [{ emailAddress: { name: 'Recipient', address: 'recipient@test.com' } }],
      receivedDateTime: new Date(Date.now() - i * 60000).toISOString(),
      bodyPreview: `Preview of message ${i}...`,
      body: { contentType: 'Text', content: options.bodyContent || `Full body of message ${i}` },
      isRead: i % 3 !== 0,
      hasAttachments: i % 5 === 0,
      importance: i % 10 === 0 ? 'high' : 'normal',
      flag: { flagStatus: i % 7 === 0 ? 'flagged' : 'notFlagged' },
      categories: i % 4 === 0 ? ['Important'] : [],
    });
  }
  return messages;
}

/**
 * Generate a message with a large body for stress testing.
 */
export function generateLargeBodyMessage(bodySizeBytes) {
  return {
    id: `large-msg-${Date.now()}`,
    subject: 'Large body test message',
    from: { emailAddress: { name: 'Sender', address: 'sender@test.com' } },
    toRecipients: [{ emailAddress: { name: 'Recipient', address: 'recipient@test.com' } }],
    receivedDateTime: new Date().toISOString(),
    bodyPreview: 'Large body...',
    body: { contentType: 'Text', content: 'X'.repeat(bodySizeBytes) },
    isRead: true,
    hasAttachments: false,
    importance: 'normal',
    flag: { flagStatus: 'notFlagged' },
    categories: [],
  };
}

/**
 * Generate a message with unicode-heavy content.
 */
export function generateUnicodeMessage(index = 0) {
  return {
    id: `unicode-${index}-${Date.now()}`,
    subject: `测试邮件 ${index} — مرحبا 🌍🚀 こんにちは`,
    from: { emailAddress: { name: '发件人 שלום', address: `unicode${index}@test.com` } },
    toRecipients: [{ emailAddress: { name: '受信者 المستلم', address: 'recipient@test.com' } }],
    receivedDateTime: new Date(Date.now() - index * 60000).toISOString(),
    bodyPreview: 'مرحبا بالعالم 🌈 こんにちは世界...',
    body: { contentType: 'Text', content: `Full body: 你好世界 مرحبا بالعالم שלום עולם 🎉🎊🎈 ${index}` },
    isRead: true,
    hasAttachments: false,
    importance: 'normal',
    flag: { flagStatus: 'notFlagged' },
    categories: [],
  };
}
