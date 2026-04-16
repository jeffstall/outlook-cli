import { describe, it, expect } from 'vitest';
import { formatOutput, attachmentList, mailDetail } from '../../../src/node/output/formatter.js';

describe('Output Formatter', () => {
  it('should format JSON output to stdout', () => {
    const logs = [];
    const originalLog = console.log;
    console.log = (...args) => logs.push(args.join(' '));

    const data = { id: '123', name: 'Test' };
    formatOutput(data, { json: true });

    console.log = originalLog;

    const output = JSON.parse(logs[0]);
    expect(output.id).toBe('123');
    expect(output.name).toBe('Test');
  });

  it('should handle null data in JSON mode', () => {
    const logs = [];
    const originalLog = console.log;
    console.log = (...args) => logs.push(args.join(' '));

    formatOutput(null, { json: true });

    console.log = originalLog;
    expect(logs[0]).toBe('null');
  });

  it('should handle empty arrays in JSON mode', () => {
    const logs = [];
    const originalLog = console.log;
    console.log = (...args) => logs.push(args.join(' '));

    formatOutput([], { json: true });

    console.log = originalLog;
    expect(JSON.parse(logs[0])).toEqual([]);
  });
});

describe('attachmentList', () => {
  it('should format attachment table with name, size, type, and inline status', () => {
    const attachments = [
      { name: 'report.pdf', size: 102400, contentType: 'application/pdf', isInline: false },
      { name: 'logo.png', size: 5120, contentType: 'image/png', isInline: true },
    ];
    const result = attachmentList(attachments);

    expect(result).toContain('report.pdf');
    expect(result).toContain('100.0 KB');
    expect(result).toContain('application/pdf');
    expect(result).toContain('logo.png');
    expect(result).toContain('5.0 KB');
    expect(result).toContain('2 attachment(s)');
  });

  it('should return "No attachments found." for empty array', () => {
    expect(attachmentList([])).toBe('No attachments found.');
  });

  it('should return "No attachments found." for null/undefined', () => {
    expect(attachmentList(null)).toBe('No attachments found.');
    expect(attachmentList(undefined)).toBe('No attachments found.');
  });

  it('should handle attachments with missing fields', () => {
    const attachments = [{ id: 'att1' }];
    const result = attachmentList(attachments);
    expect(result).toContain('unnamed');
    expect(result).toContain('0 B');
  });
});

describe('mailDetail with attachments', () => {
  it('should show attachment details when attachmentList is present', () => {
    const message = {
      from: { emailAddress: { name: 'Test', address: 'test@example.com' } },
      subject: 'With attachments',
      receivedDateTime: '2025-07-10T12:00:00Z',
      isRead: true,
      hasAttachments: true,
      id: 'msg-123',
      body: { contentType: 'Text', content: 'Hello world' },
      attachmentList: [
        { name: 'file.pdf', size: 204800, isInline: false },
        { name: 'image.jpg', size: 1024, isInline: true },
      ],
    };
    const result = mailDetail(message);

    expect(result).toContain('📎 file.pdf');
    expect(result).toContain('200.0 KB');
    expect(result).toContain('📎 image.jpg');
    expect(result).toContain('[inline]');
  });

  it('should not crash when message has no attachmentList', () => {
    const message = {
      from: { emailAddress: { name: 'Test', address: 'test@example.com' } },
      subject: 'No attachments',
      receivedDateTime: '2025-07-10T12:00:00Z',
      isRead: true,
      hasAttachments: false,
      id: 'msg-456',
      body: { contentType: 'Text', content: 'Plain message' },
    };
    const result = mailDetail(message);
    expect(result).toContain('No attachments');
    expect(result).not.toContain('📎');
  });
});
