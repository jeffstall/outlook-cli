/**
 * Tests for the mail Graph API wrappers (src/node/graph/mail.js).
 *
 * The mail module provides high-level functions for Outlook email operations:
 * listMessages, getMessage, searchMessages, createDraft, createReplyDraft,
 * createForwardDraft, moveMessage, flagMessage, markRead, and sendDraft.
 *
 * These tests mock the GraphClient to verify:
 * - Correct URL construction and OData query parameters ($top, $select, $filter, $orderby)
 * - Request body formatting (recipients, body content, flag status)
 * - Two-step draft patterns (POST createReply/createForward → PATCH with body/recipients)
 * - Well-known folder name resolution for moveMessage
 * - Error handling for missing messages, empty inboxes
 * - Delegate access path construction (/users/{email} vs /me)
 * - Edge cases: null response values, very long subjects, special characters in IDs
 *
 * Related: src/node/graph/client.js (HTTP layer tested separately in client.test.js)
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
  listAttachments,
  getAttachment,
  addAttachment,
  createUploadSession,
} from '../../../src/node/graph/mail.js';

// ── Helper: mock Graph client ───────────────────────────────────────────

function createMockClient(overrides = {}) {
  return {
    userPath: '/me',
    get: vi.fn().mockResolvedValue(overrides.get ?? { value: [] }),
    post: vi.fn().mockResolvedValue(overrides.post ?? {}),
    patch: vi.fn().mockResolvedValue(overrides.patch ?? {}),
    delete: vi.fn().mockResolvedValue(overrides.delete ?? {}),
  };
}

// ── listMessages ────────────────────────────────────────────────────────
// Verifies Inbox listing with OData query params. The default endpoint is
// /me/mailFolders/Inbox/messages with $top=25, $select for standard fields,
// and $orderby=receivedDateTime desc.

describe('listMessages', () => {
  it('should GET from Inbox by default with standard OData params', async () => {
    const client = createMockClient();
    await listMessages(client);

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('/me/mailFolders/Inbox/messages');
    expect(url).toContain('$top=25');
    expect(url).toContain('$select=');
    expect(url).toContain('$orderby=');
  });

  it('should use custom folder name', async () => {
    const client = createMockClient();
    await listMessages(client, { folder: 'Drafts' });

    expect(client.get.mock.calls[0][0]).toContain('/mailFolders/Drafts/messages');
  });

  it('should encode folder names with special characters', async () => {
    const client = createMockClient();
    await listMessages(client, { folder: 'My Folder' });

    expect(client.get.mock.calls[0][0]).toContain(encodeURIComponent('My Folder'));
  });

  it('should apply custom top limit', async () => {
    const client = createMockClient();
    await listMessages(client, { top: 10 });

    expect(client.get.mock.calls[0][0]).toContain('$top=10');
  });

  it('should append unread filter when unreadOnly is true', async () => {
    const client = createMockClient();
    await listMessages(client, { unreadOnly: true });

    expect(client.get.mock.calls[0][0]).toContain('$filter=isRead eq false');
  });

  it('should NOT append unread filter by default', async () => {
    const client = createMockClient();
    await listMessages(client);

    expect(client.get.mock.calls[0][0]).not.toContain('$filter');
  });

  it('should return response.value as messages array', async () => {
    const msgs = [{ id: '1' }, { id: '2' }];
    const client = createMockClient({ get: { value: msgs } });
    const result = await listMessages(client);

    expect(result.messages).toEqual(msgs);
  });

  it('should return empty array when response has no value', async () => {
    const client = createMockClient({ get: {} });
    const result = await listMessages(client);

    expect(result.messages).toEqual([]);
  });

  it('should use delegate userPath', async () => {
    const client = createMockClient();
    client.userPath = '/users/delegate%40example.com';
    await listMessages(client);

    expect(client.get.mock.calls[0][0]).toContain('/users/delegate%40example.com/mailFolders/');
  });
});

// ── getMessage ──────────────────────────────────────────────────────────

describe('getMessage', () => {
  it('should GET the message by ID', async () => {
    const msg = { id: 'abc', subject: 'Hello' };
    const client = createMockClient({ get: msg });

    const result = await getMessage(client, 'abc');
    expect(client.get.mock.calls[0][0]).toContain('/me/messages/abc');
    expect(result).toEqual(msg);
  });

  it('should set Prefer header when preferPlainText is true', async () => {
    const client = createMockClient({ get: { id: 'x' } });
    await getMessage(client, 'x', { preferPlainText: true });

    const opts = client.get.mock.calls[0][1];
    expect(opts.headers['Prefer']).toBe('outlook.body-content-type="text"');
  });

  it('should NOT set Prefer header by default', async () => {
    const client = createMockClient({ get: { id: 'x' } });
    await getMessage(client, 'x');

    const opts = client.get.mock.calls[0][1];
    expect(opts.headers['Prefer']).toBeUndefined();
  });

  it('should encode messageId in URL', async () => {
    const client = createMockClient({ get: {} });
    await getMessage(client, 'msg/with+special=chars');

    expect(client.get.mock.calls[0][0]).toContain(encodeURIComponent('msg/with+special=chars'));
  });
});

// ── searchMessages ──────────────────────────────────────────────────────

describe('searchMessages', () => {
  it('should construct $search query with encoded value', async () => {
    const client = createMockClient();
    await searchMessages(client, 'from:alice subject:hello');

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('$search=');
    expect(url).toContain(encodeURIComponent('from:alice subject:hello'));
  });

  it('should use default top of 25', async () => {
    const client = createMockClient();
    await searchMessages(client, 'test');

    expect(client.get.mock.calls[0][0]).toContain('$top=25');
  });

  it('should use custom top limit', async () => {
    const client = createMockClient();
    await searchMessages(client, 'test', { top: 5 });

    expect(client.get.mock.calls[0][0]).toContain('$top=5');
  });

  it('should return response.value as messages array', async () => {
    const msgs = [{ id: '1' }];
    const client = createMockClient({ get: { value: msgs } });
    const result = await searchMessages(client, 'test');

    expect(result.messages).toEqual(msgs);
  });

  it('should return empty messages array when no matches', async () => {
    const client = createMockClient({ get: {} });
    const result = await searchMessages(client, 'nonexistent');

    expect(result.messages).toEqual([]);
  });
});

// ── listFolders ─────────────────────────────────────────────────────────

describe('listFolders', () => {
  it('should GET mailFolders with $top=100', async () => {
    const client = createMockClient();
    await listFolders(client);

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('/me/mailFolders');
    expect(url).toContain('$top=100');
  });

  it('should return response.value', async () => {
    const folders = [{ id: 'f1', displayName: 'Inbox' }];
    const client = createMockClient({ get: { value: folders } });
    const result = await listFolders(client);

    expect(result).toEqual(folders);
  });

  it('should return empty array when response has no value', async () => {
    const client = createMockClient({ get: {} });
    const result = await listFolders(client);

    expect(result).toEqual([]);
  });
});

// ── createDraft ─────────────────────────────────────────────────────────

describe('createDraft', () => {
  it('should POST draft to /messages', async () => {
    const draft = {
      subject: 'Test',
      body: { contentType: 'Text', content: 'Hello' },
      toRecipients: [{ emailAddress: { address: 'bob@test.com' } }],
    };
    const client = createMockClient({ post: { id: 'new-draft', ...draft } });

    const result = await createDraft(client, draft);
    expect(client.post.mock.calls[0][0]).toBe('/me/messages');
    expect(client.post.mock.calls[0][1]).toEqual(draft);
    expect(result.id).toBe('new-draft');
  });
});

// ── createReplyDraft ────────────────────────────────────────────────────
// Graph API requires a two-step process for reply drafts:
// 1. POST /messages/{id}/createReply → creates draft with quoted body
// 2. PATCH /messages/{draftId} → adds the user's reply text
// This avoids the Graph API limitation where createReply doesn't accept a body.

describe('createReplyDraft', () => {
  it('should POST to createReply then PATCH with body (two-step)', async () => {
    const replyDraft = { id: 'reply-1', subject: 'RE: Test' };
    const client = createMockClient({ post: replyDraft, patch: {} });

    await createReplyDraft(client, 'msg-1', { body: 'My reply' });

    // Step 1: POST createReply
    expect(client.post.mock.calls[0][0]).toContain('/messages/msg-1/createReply');
    expect(client.post.mock.calls[0][1]).toEqual({});

    // Step 2: PATCH with body
    expect(client.patch).toHaveBeenCalledOnce();
    expect(client.patch.mock.calls[0][0]).toContain('/messages/reply-1');
    expect(client.patch.mock.calls[0][1]).toEqual({
      body: { contentType: 'Text', content: 'My reply' },
    });
  });

  it('should use createReplyAll when replyAll is true', async () => {
    const client = createMockClient({ post: { id: 'r2' } });
    await createReplyDraft(client, 'msg-1', { replyAll: true });

    expect(client.post.mock.calls[0][0]).toContain('/createReplyAll');
  });

  it('should skip PATCH when no body provided', async () => {
    const client = createMockClient({ post: { id: 'r3' } });
    await createReplyDraft(client, 'msg-1');

    expect(client.post).toHaveBeenCalledOnce();
    expect(client.patch).not.toHaveBeenCalled();
  });

  it('should return the reply draft from POST', async () => {
    const replyDraft = { id: 'r4', subject: 'RE: Hi' };
    const client = createMockClient({ post: replyDraft });

    const result = await createReplyDraft(client, 'msg-1');
    expect(result).toEqual(replyDraft);
  });
});

// ── createForwardDraft ──────────────────────────────────────────────────
// Similar two-step pattern to createReplyDraft:
// 1. POST /messages/{id}/createForward → creates the forward draft
// 2. PATCH /messages/{draftId} → sets toRecipients and optional comment

describe('createForwardDraft', () => {
  it('should POST createForward then PATCH with recipients (two-step)', async () => {
    const fwdDraft = { id: 'fwd-1' };
    const client = createMockClient({ post: fwdDraft, patch: {} });

    await createForwardDraft(client, 'msg-1', { to: 'alice@test.com' });

    // Step 1: POST createForward
    expect(client.post.mock.calls[0][0]).toContain('/messages/msg-1/createForward');

    // Step 2: PATCH with recipients
    expect(client.patch).toHaveBeenCalledOnce();
    const patchBody = client.patch.mock.calls[0][1];
    expect(patchBody.toRecipients).toEqual([
      { emailAddress: { address: 'alice@test.com' } },
    ]);
  });

  it('should split comma-separated recipients', async () => {
    const client = createMockClient({ post: { id: 'fwd-2' }, patch: {} });
    await createForwardDraft(client, 'msg-1', { to: 'a@t.com, b@t.com, c@t.com' });

    const patchBody = client.patch.mock.calls[0][1];
    expect(patchBody.toRecipients).toHaveLength(3);
    expect(patchBody.toRecipients[1].emailAddress.address).toBe('b@t.com');
  });

  it('should include comment as body when provided', async () => {
    const client = createMockClient({ post: { id: 'fwd-3' }, patch: {} });
    await createForwardDraft(client, 'msg-1', { to: 'a@t.com', comment: 'FYI' });

    const patchBody = client.patch.mock.calls[0][1];
    expect(patchBody.body).toEqual({ contentType: 'Text', content: 'FYI' });
  });

  it('should NOT include body when no comment', async () => {
    const client = createMockClient({ post: { id: 'fwd-4' }, patch: {} });
    await createForwardDraft(client, 'msg-1', { to: 'a@t.com' });

    const patchBody = client.patch.mock.calls[0][1];
    expect(patchBody.body).toBeUndefined();
  });
});

// ── moveMessage ─────────────────────────────────────────────────────────
// moveMessage resolves well-known folder names (Inbox, Drafts, etc.) to
// their folder IDs via GET /mailFolders/{name}, then POST /messages/{id}/move.
// Non-well-known names are passed through as-is (assumed to be folder IDs).

describe('moveMessage', () => {
  it('should resolve well-known folder name to ID then POST move', async () => {
    const client = createMockClient();
    // First call: GET folder → returns folder with ID
    client.get.mockResolvedValueOnce({ id: 'folder-id-123' });
    // Second call would be if needed
    client.post.mockResolvedValueOnce({ id: 'moved-msg' });

    await moveMessage(client, 'msg-1', 'Archive');

    // Should resolve folder name
    expect(client.get.mock.calls[0][0]).toContain('/mailFolders/Archive');
    // Should POST /move with resolved ID
    expect(client.post.mock.calls[0][0]).toContain('/messages/msg-1/move');
    expect(client.post.mock.calls[0][1]).toEqual({ destinationId: 'folder-id-123' });
  });

  it('should pass through non-well-known names as-is', async () => {
    const client = createMockClient();
    client.post.mockResolvedValueOnce({});

    await moveMessage(client, 'msg-1', 'custom-folder-id-abc');

    // Should NOT attempt folder resolution
    expect(client.get).not.toHaveBeenCalled();
    expect(client.post.mock.calls[0][1]).toEqual({ destinationId: 'custom-folder-id-abc' });
  });

  it('should fall back to name if folder resolution fails', async () => {
    const client = createMockClient();
    client.get.mockRejectedValueOnce(new Error('Not found'));
    client.post.mockResolvedValueOnce({});

    await moveMessage(client, 'msg-1', 'Inbox');

    // Should still POST move with the original name
    expect(client.post.mock.calls[0][1]).toEqual({ destinationId: 'Inbox' });
  });

  for (const name of ['Inbox', 'Drafts', 'SentItems', 'DeletedItems', 'Archive', 'JunkEmail']) {
    it(`should attempt to resolve well-known folder: ${name}`, async () => {
      const client = createMockClient();
      client.get.mockResolvedValueOnce({ id: `${name}-id` });
      client.post.mockResolvedValueOnce({});

      await moveMessage(client, 'msg-1', name);
      expect(client.get).toHaveBeenCalledOnce();
    });
  }
});

// ── flagMessage ─────────────────────────────────────────────────────────

describe('flagMessage', () => {
  it('should PATCH with flagged status when flagged=true', async () => {
    const client = createMockClient();
    await flagMessage(client, 'msg-1', true);

    expect(client.patch.mock.calls[0][0]).toContain('/messages/msg-1');
    expect(client.patch.mock.calls[0][1]).toEqual({
      flag: { flagStatus: 'flagged' },
    });
  });

  it('should PATCH with notFlagged status when flagged=false', async () => {
    const client = createMockClient();
    await flagMessage(client, 'msg-1', false);

    expect(client.patch.mock.calls[0][1]).toEqual({
      flag: { flagStatus: 'notFlagged' },
    });
  });
});

// ── markRead ────────────────────────────────────────────────────────────

describe('markRead', () => {
  it('should PATCH isRead=true', async () => {
    const client = createMockClient();
    await markRead(client, 'msg-1', true);

    expect(client.patch.mock.calls[0][0]).toContain('/messages/msg-1');
    expect(client.patch.mock.calls[0][1]).toEqual({ isRead: true });
  });

  it('should PATCH isRead=false', async () => {
    const client = createMockClient();
    await markRead(client, 'msg-1', false);

    expect(client.patch.mock.calls[0][1]).toEqual({ isRead: false });
  });
});

// ── sendDraft ───────────────────────────────────────────────────────────

describe('sendDraft', () => {
  it('should POST to /send with null body', async () => {
    const client = createMockClient();
    await sendDraft(client, 'draft-1');

    expect(client.post.mock.calls[0][0]).toContain('/messages/draft-1/send');
    expect(client.post.mock.calls[0][1]).toBeNull();
  });

  it('should encode messageId', async () => {
    const client = createMockClient();
    await sendDraft(client, 'id/special');

    expect(client.post.mock.calls[0][0]).toContain(encodeURIComponent('id/special'));
  });
});

// ── Edge cases ──────────────────────────────────────────────────────────
// Covers defensive handling of unexpected Graph API responses: null values,
// missing properties, and extremely large string fields.

describe('edge cases', () => {
  it('should handle null response values gracefully', async () => {
    const client = createMockClient({ get: { value: null } });
    const result = await listMessages(client);
    expect(result.messages).toEqual([]);
  });

  it('should handle missing value property in response', async () => {
    const client = createMockClient({ get: { '@odata.context': 'some-url' } });
    const result = await searchMessages(client, 'test');
    expect(result.messages).toEqual([]);
  });

  it('should handle messages with very long subjects', async () => {
    const longSubject = 'A'.repeat(10000);
    const client = createMockClient({ get: { value: [{ id: '1', subject: longSubject }] } });
    const result = await listMessages(client);
    expect(result.messages[0].subject).toBe(longSubject);
  });
});

// ── Attachment operations ───────────────────────────────────────────────
// Tests for listAttachments, getAttachment, addAttachment, and createUploadSession.
// These verify correct URL construction, request body formatting, and response handling.

describe('listAttachments', () => {
  it('should list attachments for a message', async () => {
    const mockAttachments = [
      { id: 'att1', name: 'report.pdf', contentType: 'application/pdf', size: 102400, isInline: false },
      { id: 'att2', name: 'logo.png', contentType: 'image/png', size: 5120, isInline: true },
    ];
    const client = createMockClient({ get: { value: mockAttachments } });

    const result = await listAttachments(client, 'msg-123');

    expect(result).toHaveLength(2);
    expect(result[0].name).toBe('report.pdf');
    expect(result[1].isInline).toBe(true);
    expect(client.get).toHaveBeenCalledWith(
      expect.stringContaining('/me/messages/msg-123/attachments')
    );
  });

  it('should return empty array when no attachments', async () => {
    const client = createMockClient({ get: { value: [] } });
    const result = await listAttachments(client, 'msg-456');
    expect(result).toEqual([]);
  });

  it('should handle response with no value array', async () => {
    const client = createMockClient({ get: {} });
    const result = await listAttachments(client, 'msg-789');
    expect(result).toEqual([]);
  });

  it('should use delegate path for shared mailboxes', async () => {
    const client = createMockClient({ get: { value: [] } });
    client.userPath = '/users/shared%40example.com';

    await listAttachments(client, 'msg-shared');

    expect(client.get).toHaveBeenCalledWith(
      expect.stringContaining('/users/shared%40example.com/messages/msg-shared/attachments')
    );
  });

  it('should include $select for metadata-only fields', async () => {
    const client = createMockClient({ get: { value: [] } });
    await listAttachments(client, 'msg-select');

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('$select=');
    expect(url).toContain('name');
    expect(url).toContain('size');
    expect(url).not.toContain('contentBytes');
  });
});

describe('getAttachment', () => {
  it('should get attachment with content bytes', async () => {
    const mockAttachment = {
      id: 'att1',
      name: 'document.pdf',
      contentType: 'application/pdf',
      contentBytes: 'SGVsbG8gV29ybGQ=',
      size: 11,
    };
    const client = createMockClient({ get: mockAttachment });

    const result = await getAttachment(client, 'msg-123', 'att1');

    expect(result.contentBytes).toBe('SGVsbG8gV29ybGQ=');
    expect(client.get).toHaveBeenCalledWith(
      expect.stringContaining('/me/messages/msg-123/attachments/att1')
    );
  });

  it('should encode special characters in IDs', async () => {
    const client = createMockClient({ get: {} });
    await getAttachment(client, 'msg+special/chars', 'att+id/test');

    const url = client.get.mock.calls[0][0];
    expect(url).toContain(encodeURIComponent('msg+special/chars'));
    expect(url).toContain(encodeURIComponent('att+id/test'));
  });
});

describe('addAttachment', () => {
  it('should POST a file attachment to a draft', async () => {
    const client = createMockClient({ post: { id: 'new-att-1' } });

    const result = await addAttachment(client, 'draft-123', {
      name: 'test.txt',
      contentType: 'text/plain',
      contentBytes: 'dGVzdCBjb250ZW50',
    });

    expect(result.id).toBe('new-att-1');
    expect(client.post).toHaveBeenCalledWith(
      expect.stringContaining('/me/messages/draft-123/attachments'),
      expect.objectContaining({
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: 'test.txt',
        contentType: 'text/plain',
        contentBytes: 'dGVzdCBjb250ZW50',
      })
    );
  });

  it('should default contentType to application/octet-stream', async () => {
    const client = createMockClient({ post: {} });

    await addAttachment(client, 'draft-456', {
      name: 'mystery.bin',
      contentBytes: 'AAAA',
    });

    const body = client.post.mock.calls[0][1];
    expect(body.contentType).toBe('application/octet-stream');
  });
});

describe('createUploadSession', () => {
  it('should POST upload session descriptor for large files', async () => {
    const client = createMockClient({
      post: { uploadUrl: 'https://upload.example.com/session-123' },
    });

    const descriptor = {
      AttachmentItem: { attachmentType: 'file', name: 'large-video.mp4', size: 50000000 },
    };

    const result = await createUploadSession(client, 'draft-789', descriptor);

    expect(result.uploadUrl).toContain('session-123');
    expect(client.post).toHaveBeenCalledWith(
      expect.stringContaining('/me/messages/draft-789/attachments/createUploadSession'),
      descriptor
    );
  });
});
