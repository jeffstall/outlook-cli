const MAIL_FIELDS = 'id,subject,from,receivedDateTime,bodyPreview,isRead,importance,flag,hasAttachments';

/**
 * List messages in a folder.
 */
export async function listMessages(client, options = {}) {
  const folder = options.folder || 'Inbox';
  const top = options.top || 25;
  const select = options.select || MAIL_FIELDS;
  const orderby = options.orderby || 'receivedDateTime desc';

  let path = `/me/mailFolders/${encodeURIComponent(folder)}/messages`;
  path += `?$top=${top}&$select=${select}&$orderby=${encodeURIComponent(orderby)}`;

  if (options.unreadOnly) {
    path += `&$filter=isRead eq false`;
  }

  const response = await client.get(path);
  return response.value || [];
}

/**
 * Get a single message by ID.
 */
export async function getMessage(client, messageId, options = {}) {
  const headers = {};
  if (options.preferPlainText) {
    headers['Prefer'] = 'outlook.body-content-type="text"';
  }

  return client.get(`/me/messages/${encodeURIComponent(messageId)}`, { headers });
}

/**
 * Search messages using Graph API $search.
 */
export async function searchMessages(client, query, options = {}) {
  const top = options.top || 25;
  const select = options.select || MAIL_FIELDS;

  const path = `/me/messages?$search="${encodeURIComponent(query)}"&$top=${top}&$select=${select}`;
  const response = await client.get(path);
  return response.value || [];
}

/**
 * List mail folders.
 */
export async function listFolders(client) {
  const path = '/me/mailFolders?$top=100';
  const response = await client.get(path);
  return response.value || [];
}

/**
 * Create a draft message in the Drafts folder.
 */
export async function createDraft(client, draft) {
  return client.post('/me/messages', draft);
}

/**
 * Create a reply draft for a message.
 */
export async function createReplyDraft(client, messageId, options = {}) {
  const endpoint = options.replyAll
    ? `/me/messages/${encodeURIComponent(messageId)}/createReplyAll`
    : `/me/messages/${encodeURIComponent(messageId)}/createReply`;

  const replyDraft = await client.post(endpoint, {});

  // If a body was provided, patch the reply draft
  if (options.body) {
    await client.patch(`/me/messages/${encodeURIComponent(replyDraft.id)}`, {
      body: { contentType: 'Text', content: options.body },
    });
  }

  return replyDraft;
}

/**
 * Create a forward draft for a message.
 */
export async function createForwardDraft(client, messageId, options = {}) {
  const forwardDraft = await client.post(
    `/me/messages/${encodeURIComponent(messageId)}/createForward`,
    {}
  );

  // Patch with recipients and optional comment
  const patch = {
    toRecipients: options.to.split(',').map(addr => ({
      emailAddress: { address: addr.trim() },
    })),
  };

  if (options.comment) {
    patch.body = { contentType: 'Text', content: options.comment };
  }

  await client.patch(`/me/messages/${encodeURIComponent(forwardDraft.id)}`, patch);
  return forwardDraft;
}

/**
 * Move a message to a folder (by name or ID).
 */
export async function moveMessage(client, messageId, folderNameOrId) {
  // Try to resolve well-known folder names
  const wellKnown = ['Inbox', 'Drafts', 'SentItems', 'DeletedItems', 'Archive', 'JunkEmail'];
  let destinationId = folderNameOrId;

  if (wellKnown.includes(folderNameOrId)) {
    // Well-known folders can be used directly as IDs
    try {
      const folder = await client.get(`/me/mailFolders/${folderNameOrId}`);
      destinationId = folder.id;
    } catch {
      // Fall through — maybe it's already an ID
    }
  }

  return client.post(`/me/messages/${encodeURIComponent(messageId)}/move`, {
    destinationId,
  });
}

/**
 * Flag or unflag a message.
 */
export async function flagMessage(client, messageId, flagged) {
  return client.patch(`/me/messages/${encodeURIComponent(messageId)}`, {
    flag: { flagStatus: flagged ? 'flagged' : 'notFlagged' },
  });
}

/**
 * Mark a message as read or unread.
 */
export async function markRead(client, messageId, isRead) {
  return client.patch(`/me/messages/${encodeURIComponent(messageId)}`, {
    isRead,
  });
}
