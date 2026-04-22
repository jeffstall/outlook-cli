/**
 * Tests for error scenarios in the mail Graph API wrappers.
 *
 * WHAT: Validates error handling for all mail operations — what happens
 * when Graph API returns errors, when arguments are invalid, when
 * operations fail mid-way through multi-step flows, etc.
 *
 * WHY: Early tests only covered happy paths. Real-world scenarios include:
 * - Graph API returning 404 for deleted messages
 * - Network timeouts during multi-step draft operations
 * - 429 rate limiting during bulk operations
 * - Permission denied on delegate mailboxes
 * - Malformed IDs with special characters
 * - The first step of a two-step operation succeeding but the second failing
 *
 * HOW TO DEBUG: Each test simulates a specific error condition by configuring
 * the mock client to reject with a specific error. If a test fails:
 * (1) Check if the function signature changed in src/node/graph/mail.js
 * (2) Check if error handling was modified in the function under test
 * (3) Verify the mock client correctly simulates the error condition
 *
 * CROSS-RUNTIME: Both Node.js and C# implementations should produce
 * equivalent error behavior. The C# tests are in test/dotnet/.
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import {
  listMessages,
  getMessage,
  searchMessages,
  listFolders,
  createDraft,
  createReplyDraft,
  createForwardDraft,
  moveMessage,
  flagMessage,
  markRead,
  sendDraft,
  deleteMessage,
  listAttachments,
  getAttachment,
  addAttachment,
  createUploadSession,
} from '../../../src/node/graph/mail.js';

// ── Helper: mock Graph client ────────────────────────────────────────────

function createMockClient(overrides = {}) {
  return {
    userPath: '/me',
    get: vi.fn().mockResolvedValue(overrides.get ?? { value: [] }),
    post: vi.fn().mockResolvedValue(overrides.post ?? {}),
    patch: vi.fn().mockResolvedValue(overrides.patch ?? {}),
    delete: vi.fn().mockResolvedValue(overrides.delete ?? {}),
  };
}

function graphError(statusCode, message, code) {
  const err = new Error(message);
  err.statusCode = statusCode;
  err.code = code || 'ErrorItemNotFound';
  return err;
}

// ── deleteMessage tests (previously missing) ─────────────────────────────

describe('deleteMessage', () => {
  it('should call DELETE with correct URL', async () => {
    const client = createMockClient();
    await deleteMessage(client, 'msg-123');
    expect(client.delete).toHaveBeenCalledWith('/me/messages/msg-123');
  });

  it('should encode messageId with special characters', async () => {
    const client = createMockClient();

    // Graph message IDs can contain + and = (base64-like)
    await deleteMessage(client, 'AAMkAD+test/123=');
    expect(client.delete).toHaveBeenCalledWith(
      `/me/messages/${encodeURIComponent('AAMkAD+test/123=')}`
    );
  });

  it('should use delegate path when configured', async () => {
    const client = createMockClient();
    client.userPath = '/users/delegate%40example.com';
    await deleteMessage(client, 'msg-456');
    expect(client.delete).toHaveBeenCalledWith(
      '/users/delegate%40example.com/messages/msg-456'
    );
  });

  it('should propagate Graph API 404 error', async () => {
    const client = createMockClient();
    client.delete.mockRejectedValue(graphError(404, 'The specified object was not found.'));
    await expect(deleteMessage(client, 'nonexistent')).rejects.toThrow('not found');
  });

  it('should propagate Graph API 403 error', async () => {
    const client = createMockClient();
    client.delete.mockRejectedValue(graphError(403, 'Access denied', 'ErrorAccessDenied'));
    await expect(deleteMessage(client, 'msg-789')).rejects.toThrow('Access denied');
  });
});

// ── Error paths for listMessages ─────────────────────────────────────────

describe('listMessages error handling', () => {
  it('should propagate network error', async () => {
    const client = createMockClient();
    client.get.mockRejectedValue(new Error('ECONNREFUSED'));
    await expect(listMessages(client)).rejects.toThrow('ECONNREFUSED');
  });

  it('should propagate 401 unauthorized', async () => {
    const client = createMockClient();
    client.get.mockRejectedValue(graphError(401, 'InvalidAuthenticationToken'));
    await expect(listMessages(client)).rejects.toThrow('InvalidAuthenticationToken');
  });

  it('should propagate 429 throttling error', async () => {
    const client = createMockClient();
    const err = graphError(429, 'Request was throttled');
    err.retryAfter = 60;
    client.get.mockRejectedValue(err);
    await expect(listMessages(client)).rejects.toThrow('throttled');
  });

  it('should handle empty folder (no messages)', async () => {
    const client = createMockClient({ get: { value: [] } });
    const result = await listMessages(client, { folder: 'Drafts' });
    expect(result.messages).toEqual([]);
  });

  it('should propagate folder-not-found error', async () => {
    const client = createMockClient();
    client.get.mockRejectedValue(graphError(404, 'The specified folder was not found.'));
    await expect(listMessages(client, { folder: 'NonExistentFolder' })).rejects.toThrow('not found');
  });
});

// ── Error paths for getMessage ───────────────────────────────────────────

describe('getMessage error handling', () => {
  it('should propagate 404 for deleted message', async () => {
    const client = createMockClient();
    client.get.mockRejectedValue(graphError(404, 'Resource not found'));
    await expect(getMessage(client, 'deleted-msg')).rejects.toThrow('not found');
  });

  it('should propagate 403 for permission denied on delegate', async () => {
    const client = createMockClient();
    client.userPath = '/users/other%40example.com';
    client.get.mockRejectedValue(graphError(403, 'Access is denied.'));
    await expect(getMessage(client, 'msg-123')).rejects.toThrow('denied');
  });

  it('should handle timeout error', async () => {
    const client = createMockClient();
    const err = new Error('The operation was aborted');
    err.name = 'AbortError';
    client.get.mockRejectedValue(err);
    await expect(getMessage(client, 'msg-123')).rejects.toThrow('aborted');
  });
});

// ── Error paths for createDraft ──────────────────────────────────────────

describe('createDraft error handling', () => {
  it('should propagate validation error for malformed draft', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(400, 'Invalid recipient address'));
    const draft = {
      subject: 'Test',
      body: { contentType: 'Text', content: 'Hello' },
      toRecipients: [{ emailAddress: { address: 'not-an-email' } }],
    };
    await expect(createDraft(client, draft)).rejects.toThrow('Invalid recipient');
  });

  it('should propagate 403 when send scope is missing', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(403, 'Insufficient privileges'));
    const draft = { subject: 'Test', body: { contentType: 'Text', content: 'Hi' } };
    await expect(createDraft(client, draft)).rejects.toThrow('privileges');
  });
});

// ── Two-step operation failures ──────────────────────────────────────────

describe('createReplyDraft error handling (two-step operation)', () => {
  it('should propagate error when POST createReply fails', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(404, 'Original message not found'));
    await expect(
      createReplyDraft(client, 'deleted-msg', { comment: 'Reply' })
    ).rejects.toThrow('not found');
  });

  it('should propagate error when PATCH body update fails after POST succeeds', async () => {
    const client = createMockClient();

    // POST createReply succeeds, returns draft
    client.post.mockResolvedValue({ id: 'new-draft-id' });

    // PATCH to update body fails
    client.patch.mockRejectedValue(graphError(500, 'Internal server error'));

    // Must pass body option to trigger the PATCH step
    await expect(
      createReplyDraft(client, 'msg-123', { body: 'Reply text' })
    ).rejects.toThrow('server error');
  });
});

describe('createForwardDraft error handling (two-step operation)', () => {
  it('should propagate error when POST createForward fails', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(404, 'Message not found'));
    await expect(
      createForwardDraft(client, 'deleted-msg', { to: 'bob@example.com', comment: 'FYI' })
    ).rejects.toThrow('not found');
  });

  it('should propagate error when PATCH recipients update fails', async () => {
    const client = createMockClient();
    client.post.mockResolvedValue({ id: 'fwd-draft-id' });
    client.patch.mockRejectedValue(graphError(400, 'Invalid recipient'));
    await expect(
      createForwardDraft(client, 'msg-123', { to: 'invalid@@email', comment: 'FYI' })
    ).rejects.toThrow('Invalid recipient');
  });
});

// ── Error paths for moveMessage ──────────────────────────────────────────

describe('moveMessage error handling', () => {
  it('should handle folder lookup failure gracefully for well-known folders', async () => {
    const client = createMockClient();

    // For well-known folders, GET fails → falls through to using the name as-is
    client.get.mockRejectedValue(graphError(404, 'Folder not found'));

    // Move POST then succeeds with the name as destinationId
    client.post.mockResolvedValue({ id: 'msg-123' });

    // Should NOT throw — moveMessage catches folder lookup errors and falls through
    const result = await moveMessage(client, 'msg-123', 'Archive');
    expect(client.post).toHaveBeenCalled();
  });

  it('should propagate error when move POST fails', async () => {
    const client = createMockClient();

    // Folder lookup succeeds, returning folders list
    client.get.mockResolvedValue({ value: [{ id: 'folder-id', displayName: 'Archive' }] });

    // Move POST fails
    client.post.mockRejectedValue(graphError(409, 'Message is locked'));
    await expect(moveMessage(client, 'msg-123', 'Archive')).rejects.toThrow('locked');
  });
});

// ── Error paths for sendDraft ────────────────────────────────────────────

describe('sendDraft error handling', () => {
  it('should propagate 404 when draft no longer exists', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(404, 'Draft not found'));
    await expect(sendDraft(client, 'deleted-draft')).rejects.toThrow('not found');
  });

  it('should propagate 400 when message is not a draft', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(400, 'Cannot send a non-draft message'));
    await expect(sendDraft(client, 'sent-msg-123')).rejects.toThrow('non-draft');
  });

  it('should propagate 403 when Mail.Send scope is missing', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(403, 'Insufficient scope'));
    await expect(sendDraft(client, 'draft-123')).rejects.toThrow('scope');
  });
});

// ── Error paths for flag/markRead ────────────────────────────────────────

describe('flagMessage error handling', () => {
  it('should propagate 404 for nonexistent message', async () => {
    const client = createMockClient();
    client.patch.mockRejectedValue(graphError(404, 'Message not found'));
    await expect(flagMessage(client, 'gone-msg', true)).rejects.toThrow('not found');
  });
});

describe('markRead error handling', () => {
  it('should propagate 404 for nonexistent message', async () => {
    const client = createMockClient();
    client.patch.mockRejectedValue(graphError(404, 'Message not found'));
    await expect(markRead(client, 'gone-msg', true)).rejects.toThrow('not found');
  });
});

// ── Attachment error paths ───────────────────────────────────────────────

describe('listAttachments error handling', () => {
  it('should propagate 404 when message does not exist', async () => {
    const client = createMockClient();
    client.get.mockRejectedValue(graphError(404, 'Message not found'));
    await expect(listAttachments(client, 'deleted-msg')).rejects.toThrow('not found');
  });
});

describe('getAttachment error handling', () => {
  it('should propagate 404 when attachment does not exist', async () => {
    const client = createMockClient();
    client.get.mockRejectedValue(graphError(404, 'Attachment not found'));
    await expect(getAttachment(client, 'msg-1', 'att-gone')).rejects.toThrow('not found');
  });
});

describe('addAttachment error handling', () => {
  it('should propagate 413 when attachment is too large', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(413, 'Request body too large'));
    const att = { name: 'huge.zip', contentBytes: 'base64data', contentType: 'application/zip' };
    await expect(addAttachment(client, 'msg-1', att)).rejects.toThrow('too large');
  });

  it('should propagate 400 for invalid attachment data', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(400, 'Invalid base64 content'));
    const att = { name: 'bad.txt', contentBytes: '!!!not-base64!!!', contentType: 'text/plain' };
    await expect(addAttachment(client, 'msg-1', att)).rejects.toThrow('Invalid');
  });
});

describe('createUploadSession error handling', () => {
  it('should propagate 400 for invalid upload descriptor', async () => {
    const client = createMockClient();
    client.post.mockRejectedValue(graphError(400, 'Invalid upload metadata'));
    await expect(
      createUploadSession(client, 'msg-1', { name: '', size: -1 })
    ).rejects.toThrow('Invalid');
  });
});

// ── Special character handling in IDs ────────────────────────────────────

describe('Message ID encoding', () => {
  it('should encode messageId containing + characters', async () => {
    const client = createMockClient({ get: { id: 'test', body: { content: '' } } });
    await getMessage(client, 'AAMkAD+test+value');
    const url = client.get.mock.calls[0][0];
    expect(url).toContain(encodeURIComponent('AAMkAD+test+value'));
  });

  it('should encode messageId containing / characters', async () => {
    const client = createMockClient({ get: { id: 'test', body: { content: '' } } });
    await getMessage(client, 'AAMkAD/test/value');
    const url = client.get.mock.calls[0][0];
    expect(url).toContain(encodeURIComponent('AAMkAD/test/value'));
  });

  it('should encode messageId containing = characters', async () => {
    const client = createMockClient({ get: { id: 'test', body: { content: '' } } });
    await getMessage(client, 'AAMkAD==');
    const url = client.get.mock.calls[0][0];
    expect(url).toContain(encodeURIComponent('AAMkAD=='));
  });

  it('should handle empty messageId gracefully', async () => {
    const client = createMockClient({ get: { id: '', body: { content: '' } } });

    // Empty ID should still call the API (Graph will return 404)
    await getMessage(client, '');
    expect(client.get).toHaveBeenCalled();
  });
});

// ── Delegate access error paths ──────────────────────────────────────────

describe('Delegate access errors', () => {
  it('should use delegate path for all operations', async () => {
    const client = createMockClient({ get: { value: [] } });
    client.userPath = '/users/boss%40example.com';

    await listMessages(client, { folder: 'Inbox' });
    const url = client.get.mock.calls[0][0];
    expect(url).toContain('/users/boss%40example.com/mailFolders/');
  });

  it('should propagate 403 on delegate operations', async () => {
    const client = createMockClient();
    client.userPath = '/users/noaccess%40example.com';
    client.get.mockRejectedValue(graphError(403, 'Access denied to mailbox'));
    await expect(listMessages(client)).rejects.toThrow('Access denied');
  });

  it('should propagate 404 when delegate user does not exist', async () => {
    const client = createMockClient();
    client.userPath = '/users/nosuchuser%40example.com';
    client.get.mockRejectedValue(graphError(404, 'User not found'));
    await expect(listMessages(client)).rejects.toThrow('not found');
  });
});

// ── Concurrent/race condition scenarios ──────────────────────────────────

describe('Race condition scenarios', () => {
  it('should handle message deleted between list and read', async () => {
    const client = createMockClient();

    // List succeeds, returns messages
    client.get.mockResolvedValueOnce({
      value: [{ id: 'msg-1', subject: 'Important' }],
    });

    // Read fails because message was deleted
    client.get.mockRejectedValueOnce(graphError(404, 'Message not found'));

    const list = await listMessages(client);
    expect(list.messages).toHaveLength(1);

    await expect(getMessage(client, 'msg-1')).rejects.toThrow('not found');
  });

  it('should handle folder deleted between list and move', async () => {
    const client = createMockClient();

    // Folder lookup succeeds
    client.get.mockResolvedValueOnce({
      value: [{ id: 'folder-id', displayName: 'Archive' }],
    });

    // Move fails because folder was deleted
    client.post.mockRejectedValueOnce(graphError(404, 'Destination folder not found'));

    await expect(moveMessage(client, 'msg-1', 'Archive')).rejects.toThrow();
  });
});
