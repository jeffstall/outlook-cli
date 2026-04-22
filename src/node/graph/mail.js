/**
 * Mail Graph API wrappers.
 *
 * Every function takes a `client` object created by graph/client.js. The client exposes
 * `client.userPath` which is either "/me" (own mailbox) or "/users/{delegate-email}" (shared/
 * delegate mailbox). This single property is what enables delegate access — all URL construction
 * just prepends userPath.
 *
 * C# PORT NOTE: These map 1:1 to Microsoft.Graph SDK methods, but the SDK hides the OData query
 * parameters. Keep the raw REST patterns visible in the C# port so the query behaviour is
 * explicit and testable.
 *
 * DESIGN: createDraft and sendDraft are deliberately separate functions because they require
 * different permission scopes (Mail.ReadWrite vs Mail.Send). The two-step draft-then-send flow
 * lets the app request Mail.Send ONLY when the user actually sends, keeping the default
 * permission footprint minimal.
 */

/** Default $select fields — keep this minimal to reduce payload size. */
const MAIL_FIELDS = 'id,subject,from,receivedDateTime,bodyPreview,isRead,importance,flag,hasAttachments';

/**
 * List messages in a folder.
 *
 * Graph endpoint: GET {userPath}/mailFolders/{folder}/messages
 * Key OData params: $top, $select, $orderby, $filter (optional unread filter).
 * Uses well-known folder names (Inbox, Drafts, etc.) which Graph resolves automatically.
 */
export async function listMessages(client, options = {}) {
  const folder = options.folder || 'Inbox';
  const top = options.top || 25;
  const skip = options.skip || 0;
  const select = options.select || MAIL_FIELDS;
  const orderby = options.orderby || 'receivedDateTime desc';

  let path = `${client.userPath}/mailFolders/${encodeURIComponent(folder)}/messages`;
  path += `?$top=${top}&$select=${select}&$orderby=${encodeURIComponent(orderby)}`;

  if (skip > 0) {
    path += `&$skip=${skip}`;
  }

  if (options.unreadOnly) {
    // Append $filter — can coexist with $orderby on this endpoint
    path += `&$filter=isRead eq false`;
  }

  const response = await client.get(path);
  return {
    messages: response.value || [],
    nextLink: response['@odata.nextLink'] || null,
    count: response['@odata.count'] ?? null,
  };
}

/**
 * Get a single message by ID.
 *
 * Graph endpoint: GET {userPath}/messages/{id}
 * The Prefer header tells Graph to return the body as plain text instead of HTML — useful for
 * CLI display. Without it, body.content is HTML.
 */
export async function getMessage(client, messageId, options = {}) {
  const headers = {};
  if (options.preferPlainText) {
    // outlook.body-content-type forces the body.content format; avoids
    // needing an HTML-to-text conversion on the client side.
    headers['Prefer'] = 'outlook.body-content-type="text"';
  }

  return client.get(`${client.userPath}/messages/${encodeURIComponent(messageId)}`, { headers });
}

/**
 * Search messages using Graph API $search.
 *
 * Graph endpoint: GET {userPath}/messages?$search="..."
 * $search uses KQL (Keyword Query Language) — supports from:, subject:, etc. NOTE: $search and
 * $orderby cannot be combined; Graph returns relevance-ranked results.
 */
export async function searchMessages(client, query, options = {}) {
  const top = options.top || 25;
  const skip = options.skip || 0;
  const select = options.select || MAIL_FIELDS;

  let path = `${client.userPath}/messages?$search="${encodeURIComponent(query)}"&$top=${top}&$select=${select}`;

  if (skip > 0) {
    path += `&$skip=${skip}`;
  }

  const response = await client.get(path);
  return {
    messages: response.value || [],
    nextLink: response['@odata.nextLink'] || null,
  };
}

/**
 * List mail folders.
 *
 * Graph endpoint: GET {userPath}/mailFolders
 * $top=100 is a practical ceiling; most mailboxes have far fewer top-level folders. Does NOT
 * recurse into child folders — call mailFolders/{id}/childFolders for that.
 */
export async function listFolders(client) {
  const path = `${client.userPath}/mailFolders?$top=100`;
  const response = await client.get(path);
  return response.value || [];
}

/**
 * Create a draft message in the Drafts folder.
 *
 * Graph endpoint: POST {userPath}/messages
 * POSTing to /messages (without /send) creates a draft. This only requires Mail.ReadWrite
 * scope, NOT Mail.Send — keeping the permission footprint small until the user explicitly
 * sends via sendDraft().
 */
export async function createDraft(client, draft) {
  return client.post(`${client.userPath}/messages`, draft);
}

/**
 * Create a reply draft for a message.
 *
 * Graph endpoint: POST {userPath}/messages/{id}/createReply (or createReplyAll)
 *
 * Two-step process:
 *   1. POST createReply — Graph creates a new draft with headers pre-filled
 *   2. PATCH the draft to set body text (Graph doesn't accept body in createReply)
 * This two-step is required because the createReply endpoint ignores body content.
 */
export async function createReplyDraft(client, messageId, options = {}) {
  const endpoint = options.replyAll
    ? `${client.userPath}/messages/${encodeURIComponent(messageId)}/createReplyAll`
    : `${client.userPath}/messages/${encodeURIComponent(messageId)}/createReply`;

  // Step 1: Create the reply shell (recipients, subject "RE:" prefix pre-populated)
  const replyDraft = await client.post(endpoint, {});

  // Step 2: If a body was provided, patch the reply draft
  if (options.body) {
    await client.patch(`${client.userPath}/messages/${encodeURIComponent(replyDraft.id)}`, {
      body: { contentType: 'Text', content: options.body },
    });
  }

  return replyDraft;
}

/**
 * Create a forward draft for a message.
 *
 * Graph endpoint: POST {userPath}/messages/{id}/createForward
 *
 * Same two-step pattern as createReplyDraft:
 *   1. POST createForward — creates the draft with original message attached
 *   2. PATCH — add toRecipients and optional comment (body)
 * createForward doesn't accept recipients inline, so PATCH is mandatory.
 */
export async function createForwardDraft(client, messageId, options = {}) {
  // Step 1: Create forward shell (original message content included)
  const forwardDraft = await client.post(
    `${client.userPath}/messages/${encodeURIComponent(messageId)}/createForward`,
    {}
  );

  // Step 2: Patch with recipients and optional comment
  const patch = {
    toRecipients: options.to.split(',').map(addr => ({
      emailAddress: { address: addr.trim() },
    })),
  };

  if (options.comment) {
    patch.body = { contentType: 'Text', content: options.comment };
  }

  await client.patch(`${client.userPath}/messages/${encodeURIComponent(forwardDraft.id)}`, patch);
  return forwardDraft;
}

/**
 * Move a message to a folder (by name or ID).
 *
 * Graph endpoint: POST {userPath}/messages/{id}/move
 * The /move action requires a folder ID, not a name. For well-known folder names (Inbox,
 * Drafts, etc.) we first resolve the name to its ID via a GET. If resolution fails, we pass
 * the value through as-is — it may already be an ID.
 */
export async function moveMessage(client, messageId, folderNameOrId) {
  const wellKnown = ['Inbox', 'Drafts', 'SentItems', 'DeletedItems', 'Archive', 'JunkEmail'];
  let destinationId = folderNameOrId;

  // Resolve well-known folder names to their IDs so the move action succeeds
  if (wellKnown.includes(folderNameOrId)) {
    try {
      const folder = await client.get(`${client.userPath}/mailFolders/${folderNameOrId}`);
      destinationId = folder.id;
    } catch {
      // Fall through — maybe it's already an ID
    }
  }

  return client.post(`${client.userPath}/messages/${encodeURIComponent(messageId)}/move`, {
    destinationId,
  });
}

/**
 * Flag or unflag a message.
 *
 * Graph endpoint: PATCH {userPath}/messages/{id}
 * Uses the flag.flagStatus property — Graph only supports 'flagged' and 'notFlagged' (there's
 * also 'complete' but we don't expose it).
 */
export async function flagMessage(client, messageId, flagged) {
  return client.patch(`${client.userPath}/messages/${encodeURIComponent(messageId)}`, {
    flag: { flagStatus: flagged ? 'flagged' : 'notFlagged' },
  });
}

/**
 * Mark a message as read or unread.
 *
 * Graph endpoint: PATCH {userPath}/messages/{id}
 */
export async function markRead(client, messageId, isRead) {
  return client.patch(`${client.userPath}/messages/${encodeURIComponent(messageId)}`, {
    isRead,
  });
}

/**
 * Send an existing draft message.
 *
 * Graph endpoint: POST {userPath}/messages/{id}/send
 * Requires Mail.Send (own mailbox) or Mail.Send.Shared (delegate mailbox). The body is null
 * because /send takes no payload — it sends the draft as-is. This is intentionally separate
 * from createDraft so the app can operate with only Mail.ReadWrite until the user explicitly
 * chooses to send.
 */
export async function sendDraft(client, messageId) {
  return client.post(`${client.userPath}/messages/${encodeURIComponent(messageId)}/send`, null);
}

/**
 * Delete a message (soft-delete).
 *
 * Graph endpoint: DELETE {userPath}/messages/{id}
 * This performs a soft-delete: the message is moved to Deleted Items. If the message is already
 * in Deleted Items, it is permanently deleted.
 */
export async function deleteMessage(client, messageId) {
  return client.delete(`${client.userPath}/messages/${encodeURIComponent(messageId)}`);
}

// ─── Attachment operations ───────────────────────────────────────────

/** Default $select fields for attachment metadata. */
const ATTACHMENT_FIELDS = 'id,name,contentType,size,isInline,lastModifiedDateTime';

/**
 * List attachments on a message.
 *
 * Graph endpoint: GET {userPath}/messages/{id}/attachments
 * Returns metadata only (not content bytes) to keep payloads small. Use getAttachment() to
 * download individual attachment content.
 */
export async function listAttachments(client, messageId, options = {}) {
  const select = options.select || ATTACHMENT_FIELDS;
  const path = `${client.userPath}/messages/${encodeURIComponent(messageId)}/attachments?$select=${select}`;
  const response = await client.get(path);
  return response.value || [];
}

/**
 * Get a single attachment with content bytes.
 *
 * Graph endpoint: GET {userPath}/messages/{msgId}/attachments/{attId}
 * Returns the full attachment object including contentBytes (base64-encoded). For file
 * attachments, contentBytes is the binary content of the file.
 */
export async function getAttachment(client, messageId, attachmentId) {
  const path = `${client.userPath}/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`;
  return client.get(path);
}

/**
 * Add a file attachment to a draft message.
 *
 * Graph endpoint: POST {userPath}/messages/{id}/attachments
 * The attachment body must include name, contentType, and contentBytes (base64). Maximum size
 * for inline attachments is 3MB. For larger files, use upload sessions.
 *
 * @param {object} client - GraphClient instance
 * @param {string} messageId - Draft message ID
 * @param {object} attachment - { name, contentType, contentBytes }
 *   contentBytes must be base64-encoded string of the file content.
 */
export async function addAttachment(client, messageId, attachment) {
  const body = {
    '@odata.type': '#microsoft.graph.fileAttachment',
    name: attachment.name,
    contentType: attachment.contentType || 'application/octet-stream',
    contentBytes: attachment.contentBytes,
  };
  const path = `${client.userPath}/messages/${encodeURIComponent(messageId)}/attachments`;
  return client.post(path, body);
}

/**
 * Create an upload session for large attachments (>3MB).
 *
 * Graph endpoint: POST {userPath}/messages/{id}/attachments/createUploadSession
 * Returns an uploadUrl for chunked upload via PUT requests. Caller must handle the chunked
 * upload protocol (PUT with Content-Range headers).
 *
 * @param {object} client - GraphClient instance
 * @param {string} messageId - Draft message ID
 * @param {object} descriptor - { AttachmentItem: { attachmentType, name, size } }
 */
export async function createUploadSession(client, messageId, descriptor) {
  const path = `${client.userPath}/messages/${encodeURIComponent(messageId)}/attachments/createUploadSession`;
  return client.post(path, descriptor);
}
