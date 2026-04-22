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
  // WHY: The Inbox listing is the most common entry point — if the default
  // endpoint, $top, $select, or $orderby are wrong, users see no mail or
  // get incomplete fields. Failure means listMessages() broke its URL template.
  it('should GET from Inbox by default with standard OData params', async () => {
    const client = createMockClient();
    await listMessages(client);

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('/me/mailFolders/Inbox/messages');
    expect(url).toContain('$top=25');
    expect(url).toContain('$select=');
    expect(url).toContain('$orderby=');
  });

  // WHY: Users list mail from Drafts, SentItems, etc. If the folder option
  // is ignored, every listing silently falls back to Inbox — wrong data.
  // Failure means the folder parameter isn't being interpolated into the URL.
  it('should use custom folder name', async () => {
    const client = createMockClient();
    await listMessages(client, { folder: 'Drafts' });

    expect(client.get.mock.calls[0][0]).toContain('/mailFolders/Drafts/messages');
  });

  // WHY: Custom folder names often contain spaces or unicode. Without
  // encodeURIComponent, Graph returns 400 Bad Request. Failure means the
  // folder name is inserted raw, breaking any folder with special chars.
  it('should encode folder names with special characters', async () => {
    const client = createMockClient();
    await listMessages(client, { folder: 'My Folder' });

    expect(client.get.mock.calls[0][0]).toContain(encodeURIComponent('My Folder'));
  });

  // WHY: The --top flag lets users control page size for scripting and
  // bandwidth. If $top is hardcoded, the flag silently does nothing.
  // Failure means the top option is not wired into the OData query.
  it('should apply custom top limit', async () => {
    const client = createMockClient();
    await listMessages(client, { top: 10 });

    expect(client.get.mock.calls[0][0]).toContain('$top=10');
  });

  // WHY: The --unread flag filters to unread messages server-side. If the
  // $filter param is missing, unread-only mode returns all mail — defeating
  // its purpose. Failure means the unreadOnly branch is broken.
  it('should append unread filter when unreadOnly is true', async () => {
    const client = createMockClient();
    await listMessages(client, { unreadOnly: true });

    expect(client.get.mock.calls[0][0]).toContain('$filter=isRead eq false');
  });

  // WHY: Without this guard, a regression could add $filter unconditionally,
  // hiding read messages from default listings. Failure means the unread
  // filter is leaking into the normal code path.
  it('should NOT append unread filter by default', async () => {
    const client = createMockClient();
    await listMessages(client);

    expect(client.get.mock.calls[0][0]).not.toContain('$filter');
  });

  // WHY: The Graph API nests results under response.value. If the unwrap
  // logic breaks, callers receive the raw OData envelope instead of the
  // message array. Failure means the .value extraction in listMessages broke.
  it('should return response.value as messages array', async () => {
    const msgs = [{ id: '1' }, { id: '2' }];
    const client = createMockClient({ get: { value: msgs } });
    const result = await listMessages(client);

    expect(result.messages).toEqual(msgs);
  });

  // WHY: Graph sometimes returns responses without a .value key (e.g.,
  // empty folders). Without the `|| []` fallback, callers get undefined
  // and crash on .map() or .length. Failure means the null-coalesce guard
  // was removed from listMessages.
  it('should return empty array when response has no value', async () => {
    const client = createMockClient({ get: {} });
    const result = await listMessages(client);

    expect(result.messages).toEqual([]);
  });

  // WHY: Delegate access (--as user@example.com) swaps /me for
  // /users/{email}. If userPath isn't prepended, delegate commands
  // silently read the caller's own mailbox instead. Failure means the
  // URL construction ignores client.userPath.
  it('should use delegate userPath', async () => {
    const client = createMockClient();
    client.userPath = '/users/delegate%40example.com';
    await listMessages(client);

    expect(client.get.mock.calls[0][0]).toContain('/users/delegate%40example.com/mailFolders/');
  });
});

// ── getMessage ──────────────────────────────────────────────────────────

describe('getMessage', () => {
  // WHY: getMessage is the core detail view — mail read, reply, and forward
  // all depend on it. If the ID isn't interpolated into the URL correctly,
  // Graph returns 404. Failure means the URL template in getMessage is wrong.
  it('should GET the message by ID', async () => {
    const msg = { id: 'abc', subject: 'Hello' };
    const client = createMockClient({ get: msg });

    const result = await getMessage(client, 'abc');
    expect(client.get.mock.calls[0][0]).toContain('/me/messages/abc');
    expect(result).toEqual(msg);
  });

  // WHY: The Prefer header makes Graph return text/plain instead of HTML.
  // Without it, terminal rendering shows raw HTML tags. Failure means the
  // preferPlainText option no longer sets the outlook.body-content-type
  // header on the GET request.
  it('should set Prefer header when preferPlainText is true', async () => {
    const client = createMockClient({ get: { id: 'x' } });
    await getMessage(client, 'x', { preferPlainText: true });

    const opts = client.get.mock.calls[0][1];
    expect(opts.headers['Prefer']).toBe('outlook.body-content-type="text"');
  });

  // WHY: Setting the Prefer header unconditionally would break HTML
  // rendering for users who want rich content. Failure means the header
  // leaks into the default code path, downgrading all mail to plain text.
  it('should NOT set Prefer header by default', async () => {
    const client = createMockClient({ get: { id: 'x' } });
    await getMessage(client, 'x');

    const opts = client.get.mock.calls[0][1];
    expect(opts.headers['Prefer']).toBeUndefined();
  });

  // WHY: Graph message IDs can contain URL-unsafe characters (/, +, =).
  // Without encoding, the URL path breaks and Graph returns 400 or routes
  // to the wrong resource. Failure means encodeURIComponent was removed
  // from getMessage's URL construction.
  it('should encode messageId in URL', async () => {
    const client = createMockClient({ get: {} });
    await getMessage(client, 'msg/with+special=chars');

    expect(client.get.mock.calls[0][0]).toContain(encodeURIComponent('msg/with+special=chars'));
  });
});

// ── searchMessages ──────────────────────────────────────────────────────

describe('searchMessages', () => {
  // WHY: $search uses KQL syntax with special characters (colons, quotes).
  // If the query isn't URI-encoded, Graph misparses it and returns wrong
  // results or 400. Failure means searchMessages isn't encoding the query.
  it('should construct $search query with encoded value', async () => {
    const client = createMockClient();
    await searchMessages(client, 'from:alice subject:hello');

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('$search=');
    expect(url).toContain(encodeURIComponent('from:alice subject:hello'));
  });

  // WHY: Search results default to 25 like listMessages for UI consistency.
  // If the default changes, pagination and display assumptions break.
  // Failure means the default top value in searchMessages was altered.
  it('should use default top of 25', async () => {
    const client = createMockClient();
    await searchMessages(client, 'test');

    expect(client.get.mock.calls[0][0]).toContain('$top=25');
  });

  // WHY: Users pass --top to limit search results for scripting. If the
  // option is ignored, searches always return 25 results regardless of
  // the flag. Failure means the top option isn't wired through.
  it('should use custom top limit', async () => {
    const client = createMockClient();
    await searchMessages(client, 'test', { top: 5 });

    expect(client.get.mock.calls[0][0]).toContain('$top=5');
  });

  // WHY: Search results come in the same OData envelope as listMessages.
  // The .value unwrap must work identically or callers get raw envelopes.
  // Failure means searchMessages's response handling diverged from the
  // standard pattern.
  it('should return response.value as messages array', async () => {
    const msgs = [{ id: '1' }];
    const client = createMockClient({ get: { value: msgs } });
    const result = await searchMessages(client, 'test');

    expect(result.messages).toEqual(msgs);
  });

  // WHY: A search with zero matches must return [] not undefined, or
  // callers crash on .length/.map(). Failure means the null-coalesce
  // fallback in searchMessages was removed.
  it('should return empty messages array when no matches', async () => {
    const client = createMockClient({ get: {} });
    const result = await searchMessages(client, 'nonexistent');

    expect(result.messages).toEqual([]);
  });
});

// ── listFolders ─────────────────────────────────────────────────────────

describe('listFolders', () => {
  // WHY: Folder listing drives the `mail folders` command and moveMessage's
  // name resolution. $top=100 ensures most mailboxes return all folders
  // in one request. Failure means the endpoint or page size is wrong.
  it('should GET mailFolders with $top=100', async () => {
    const client = createMockClient();
    await listFolders(client);

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('/me/mailFolders');
    expect(url).toContain('$top=100');
  });

  // WHY: Callers expect a flat array of folder objects, not the OData
  // envelope. If .value unwrap is missing, downstream code receives
  // { value: [...] } and breaks. Failure means listFolders stopped
  // extracting .value from the response.
  it('should return response.value', async () => {
    const folders = [{ id: 'f1', displayName: 'Inbox' }];
    const client = createMockClient({ get: { value: folders } });
    const result = await listFolders(client);

    expect(result).toEqual(folders);
  });

  // WHY: A mailbox with no folders (or a permission error that returns an
  // empty response) must not crash. Failure means the `|| []` guard in
  // listFolders was removed.
  it('should return empty array when response has no value', async () => {
    const client = createMockClient({ get: {} });
    const result = await listFolders(client);

    expect(result).toEqual([]);
  });
});

// ── createDraft ─────────────────────────────────────────────────────────

describe('createDraft', () => {
  // WHY: Draft creation is the first step of the compose flow. The POST
  // body must include subject, body, and toRecipients in the exact Graph
  // schema. Failure means createDraft is posting to the wrong endpoint or
  // mangling the draft payload.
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
  // WHY: Graph's createReply endpoint ignores inline body content — the
  // reply text must be added via a separate PATCH. If either step is
  // missing, users get a blank reply or no draft at all. Failure means the
  // two-step POST+PATCH sequence in createReplyDraft is broken.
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

  // WHY: Reply-all must hit /createReplyAll instead of /createReply, or
  // CC recipients are silently dropped. Failure means the replyAll flag
  // isn't switching the endpoint path.
  it('should use createReplyAll when replyAll is true', async () => {
    const client = createMockClient({ post: { id: 'r2' } });
    await createReplyDraft(client, 'msg-1', { replyAll: true });

    expect(client.post.mock.calls[0][0]).toContain('/createReplyAll');
  });

  // WHY: When no body is provided (e.g., user will edit in Outlook), the
  // PATCH is unnecessary. An extra PATCH with undefined body could clear
  // the quoted content. Failure means createReplyDraft always PATCHes,
  // even when there's nothing to write.
  it('should skip PATCH when no body provided', async () => {
    const client = createMockClient({ post: { id: 'r3' } });
    await createReplyDraft(client, 'msg-1');

    expect(client.post).toHaveBeenCalledOnce();
    expect(client.patch).not.toHaveBeenCalled();
  });

  // WHY: Callers need the draft object (especially its id) to later send
  // or attach files. If createReplyDraft returns undefined, downstream
  // sendDraft calls fail. Failure means the POST response isn't returned.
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
  // WHY: Like reply, Graph's createForward doesn't accept recipients
  // inline — they must be set via PATCH. Without the second step, the
  // forward draft has no recipients and can't be sent. Failure means
  // the two-step POST+PATCH in createForwardDraft is broken.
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

  // WHY: The CLI accepts "a@t.com, b@t.com" as a single --to value. If
  // comma splitting is broken, all addresses merge into one malformed
  // recipient and delivery fails. Failure means the split/trim logic in
  // createForwardDraft's recipient parsing is wrong.
  it('should split comma-separated recipients', async () => {
    const client = createMockClient({ post: { id: 'fwd-2' }, patch: {} });
    await createForwardDraft(client, 'msg-1', { to: 'a@t.com, b@t.com, c@t.com' });

    const patchBody = client.patch.mock.calls[0][1];
    expect(patchBody.toRecipients).toHaveLength(3);
    expect(patchBody.toRecipients[1].emailAddress.address).toBe('b@t.com');
  });

  // WHY: The --comment flag prepends a note above the forwarded content.
  // If the comment isn't mapped to the body field in the PATCH, the
  // forward arrives with no context. Failure means the comment option
  // isn't being converted to a body object.
  it('should include comment as body when provided', async () => {
    const client = createMockClient({ post: { id: 'fwd-3' }, patch: {} });
    await createForwardDraft(client, 'msg-1', { to: 'a@t.com', comment: 'FYI' });

    const patchBody = client.patch.mock.calls[0][1];
    expect(patchBody.body).toEqual({ contentType: 'Text', content: 'FYI' });
  });

  // WHY: Sending an empty or undefined body field in the PATCH could
  // overwrite the forwarded content with blank text. Failure means the
  // body key is always present in the PATCH payload, even when empty.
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
  // WHY: moveMessage resolves friendly names like "Archive" to Graph
  // folder IDs via a GET, then POSTs /move with the ID. If the resolve
  // step is skipped, Graph may reject the move with an invalid folder
  // error. Failure means the two-step resolve+move flow is broken.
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

  // WHY: When the user passes a raw folder ID (from `mail folders`), the
  // code must NOT try to resolve it — that would 404. Failure means
  // moveMessage is calling GET /mailFolders for arbitrary strings that
  // aren't in the well-known list.
  it('should pass through non-well-known names as-is', async () => {
    const client = createMockClient();
    client.post.mockResolvedValueOnce({});

    await moveMessage(client, 'msg-1', 'custom-folder-id-abc');

    // Should NOT attempt folder resolution
    expect(client.get).not.toHaveBeenCalled();
    expect(client.post.mock.calls[0][1]).toEqual({ destinationId: 'custom-folder-id-abc' });
  });

  // WHY: If the GET for a well-known folder fails (e.g., locale mismatch,
  // permissions), moveMessage must still attempt the move with the
  // original name rather than throwing. Failure means the try/catch
  // fallback in the folder resolution was removed.
  it('should fall back to name if folder resolution fails', async () => {
    const client = createMockClient();
    client.get.mockRejectedValueOnce(new Error('Not found'));
    client.post.mockResolvedValueOnce({});

    await moveMessage(client, 'msg-1', 'Inbox');

    // Should still POST move with the original name
    expect(client.post.mock.calls[0][1]).toEqual({ destinationId: 'Inbox' });
  });

  // WHY: Each well-known name must trigger a resolution attempt. If a
  // name is missing from the list, moves to that folder silently use the
  // string name instead of the ID, which may fail in non-English locales.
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
  // WHY: Flagging sets flag.flagStatus to "flagged" via PATCH. If the
  // payload shape is wrong, Graph ignores the update silently and the
  // message stays unflagged. Failure means the flag object structure in
  // flagMessage changed.
  it('should PATCH with flagged status when flagged=true', async () => {
    const client = createMockClient();
    await flagMessage(client, 'msg-1', true);

    expect(client.patch.mock.calls[0][0]).toContain('/messages/msg-1');
    expect(client.patch.mock.calls[0][1]).toEqual({
      flag: { flagStatus: 'flagged' },
    });
  });

  // WHY: Unflagging must use "notFlagged" — not null, not false, not
  // omitted. Graph requires this exact string enum value. Failure means
  // the false branch maps to the wrong flagStatus string.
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
  // WHY: Marking as read updates the unread count and badge in Outlook
  // clients. If isRead isn't sent as a boolean true, Graph ignores the
  // update. Failure means markRead's PATCH body is malformed.
  it('should PATCH isRead=true', async () => {
    const client = createMockClient();
    await markRead(client, 'msg-1', true);

    expect(client.patch.mock.calls[0][0]).toContain('/messages/msg-1');
    expect(client.patch.mock.calls[0][1]).toEqual({ isRead: true });
  });

  // WHY: Mark-unread is used by watch rules to re-surface messages. If
  // isRead=false isn't sent correctly, the message stays read and the
  // watch rule's "mark unread" action silently fails.
  it('should PATCH isRead=false', async () => {
    const client = createMockClient();
    await markRead(client, 'msg-1', false);

    expect(client.patch.mock.calls[0][1]).toEqual({ isRead: false });
  });
});

// ── sendDraft ───────────────────────────────────────────────────────────

describe('sendDraft', () => {
  // WHY: Graph's /send endpoint requires a POST with null body (not empty
  // object). Sending {} causes a 400. Failure means sendDraft changed
  // the body to {} or undefined, breaking the send action.
  it('should POST to /send with null body', async () => {
    const client = createMockClient();
    await sendDraft(client, 'draft-1');

    expect(client.post.mock.calls[0][0]).toContain('/messages/draft-1/send');
    expect(client.post.mock.calls[0][1]).toBeNull();
  });

  // WHY: Draft IDs from Graph can contain URL-unsafe characters. Without
  // encoding, the /send URL breaks. Failure means sendDraft isn't
  // encoding the messageId in its URL construction.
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
  // WHY: Graph occasionally returns { value: null } instead of omitting
  // the key. Without guarding against null, `response.value.map()` throws
  // a TypeError. Failure means the `|| []` guard was tightened to only
  // handle undefined, missing the null case.
  it('should handle null response values gracefully', async () => {
    const client = createMockClient({ get: { value: null } });
    const result = await listMessages(client);
    expect(result.messages).toEqual([]);
  });

  // WHY: Some Graph responses include only @odata.context with no value
  // key at all (e.g., empty search results). The code must treat missing
  // .value the same as empty. Failure means searchMessages crashes when
  // the response has no value property.
  it('should handle missing value property in response', async () => {
    const client = createMockClient({ get: { '@odata.context': 'some-url' } });
    const result = await searchMessages(client, 'test');
    expect(result.messages).toEqual([]);
  });

  // WHY: Real-world spam and automated mail can have extremely long
  // subjects (10K+ chars). If listMessages truncates or chokes on large
  // strings, legitimate data is lost. Failure means a string length
  // limit or buffer issue was introduced.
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
  // WHY: Attachment listing drives the `mail attachments` command. If the
  // URL or response parsing is wrong, users see no attachments or get a
  // crash. Failure means listAttachments broke its URL template or the
  // .value extraction.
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

  // WHY: Messages without attachments return an empty .value array. If
  // this isn't handled, the display layer may crash on undefined.length.
  // Failure means listAttachments doesn't pass through the empty array.
  it('should return empty array when no attachments', async () => {
    const client = createMockClient({ get: { value: [] } });
    const result = await listAttachments(client, 'msg-456');
    expect(result).toEqual([]);
  });

  // WHY: Like other Graph endpoints, attachments may return a response
  // with no .value key. Without the `|| []` fallback, callers crash.
  // Failure means the null-coalesce guard in listAttachments was removed.
  it('should handle response with no value array', async () => {
    const client = createMockClient({ get: {} });
    const result = await listAttachments(client, 'msg-789');
    expect(result).toEqual([]);
  });

  // WHY: Delegate access must work for attachments too — shared mailbox
  // users need to list/download attachments. If userPath isn't prepended,
  // the request hits the caller's own mailbox. Failure means
  // listAttachments hardcodes /me instead of using client.userPath.
  it('should use delegate path for shared mailboxes', async () => {
    const client = createMockClient({ get: { value: [] } });
    client.userPath = '/users/shared%40example.com';

    await listAttachments(client, 'msg-shared');

    expect(client.get).toHaveBeenCalledWith(
      expect.stringContaining('/users/shared%40example.com/messages/msg-shared/attachments')
    );
  });

  // WHY: Listing attachments must NOT fetch contentBytes (the actual file
  // data) — that would download every attachment just to show metadata.
  // The $select must include name and size but exclude contentBytes.
  // Failure means listAttachments fetches full attachment content,
  // causing massive bandwidth waste.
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
  // WHY: getAttachment fetches the full attachment including contentBytes
  // (base64-encoded file data). If the URL is wrong or the response isn't
  // returned, attachment download silently fails. Failure means the
  // endpoint path or response passthrough in getAttachment broke.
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

  // WHY: Both messageId and attachmentId can contain URL-unsafe chars.
  // Both must be encoded independently or the URL path breaks. Failure
  // means one or both IDs are inserted raw into the URL.
  it('should encode special characters in IDs', async () => {
    const client = createMockClient({ get: {} });
    await getAttachment(client, 'msg+special/chars', 'att+id/test');

    const url = client.get.mock.calls[0][0];
    expect(url).toContain(encodeURIComponent('msg+special/chars'));
    expect(url).toContain(encodeURIComponent('att+id/test'));
  });
});

describe('addAttachment', () => {
  // WHY: Small attachments (<3MB) use inline POST with @odata.type set to
  // #microsoft.graph.fileAttachment. If the type annotation is missing,
  // Graph rejects the request. Failure means addAttachment's payload
  // doesn't include the required @odata.type or content fields.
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

  // WHY: When no contentType is provided (e.g., unknown file extension),
  // the code must default to application/octet-stream so Graph accepts
  // the attachment. Failure means addAttachment sends undefined as the
  // contentType, which Graph rejects.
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
  // WHY: Files >3MB must use resumable upload sessions instead of inline
  // POST. createUploadSession sends the AttachmentItem descriptor and
  // returns an uploadUrl for chunked uploads. Failure means large file
  // attachment support is broken — the endpoint or descriptor format
  // changed.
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
