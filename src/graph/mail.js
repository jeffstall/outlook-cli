const MAIL_FIELDS = 'id,subject,from,receivedDateTime,bodyPreview,isRead,importance,flag,hasAttachments';

/**
 * List messages in a folder.
 */
export async function listMessages(client, options = {}) {
  const folder = options.folder || 'Inbox';
  const top = options.top || 25;
  const select = options.select || MAIL_FIELDS;
  const orderby = options.orderby || 'receivedDateTime desc';

  let path = `${client.userPath}/mailFolders/${encodeURIComponent(folder)}/messages`;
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

  return client.get(`${client.userPath}/messages/${encodeURIComponent(messageId)}`, { headers });
}

/**
 * Search messages using Graph API $search.
 */
export async function searchMessages(client, query, options = {}) {
  const top = options.top || 25;
  const select = options.select || MAIL_FIELDS;

  const path = `${client.userPath}/messages?$search="${encodeURIComponent(query)}"&$top=${top}&$select=${select}`;
  const response = await client.get(path);
  return response.value || [];
}

/**
 * List mail folders.
 */
export async function listFolders(client) {
  const path = `${client.userPath}/mailFolders?$top=100`;
  const response = await client.get(path);
  return response.value || [];
}

/**
 * Create a draft message in the Drafts folder.
 */
export async function createDraft(client, draft) {
  return client.post(`${client.userPath}/messages`, draft);
}

/**
 * Create a reply draft for a message.
 */
export async function createReplyDraft(client, messageId, options = {}) {
  const endpoint = options.replyAll
    ? `${client.userPath}/messages/${encodeURIComponent(messageId)}/createReplyAll`
    : `${client.userPath}/messages/${encodeURIComponent(messageId)}/createReply`;

  const replyDraft = await client.post(endpoint, {});

  // If a body was provided, patch the reply draft
  if (options.body) {
    await client.patch(`${client.userPath}/messages/${encodeURIComponent(replyDraft.id)}`, {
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
    `${client.userPath}/messages/${encodeURIComponent(messageId)}/createForward`,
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

  await client.patch(`${client.userPath}/messages/${encodeURIComponent(forwardDraft.id)}`, patch);
  return forwardDraft;
}

/**
 * Move a message to a folder (by name or ID).
 */
export async function moveMessage(client, messageId, folderNameOrId) {
  const wellKnown = ['Inbox', 'Drafts', 'SentItems', 'DeletedItems', 'Archive', 'JunkEmail'];
  let destinationId = folderNameOrId;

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
 */
export async function flagMessage(client, messageId, flagged) {
  return client.patch(`${client.userPath}/messages/${encodeURIComponent(messageId)}`, {
    flag: { flagStatus: flagged ? 'flagged' : 'notFlagged' },
  });
}

/**
 * Mark a message as read or unread.
 */
export async function markRead(client, messageId, isRead) {
  return client.patch(`${client.userPath}/messages/${encodeURIComponent(messageId)}`, {
    isRead,
  });
}

/**
 * Send an existing draft message.
 * Requires Mail.Send or Mail.Send.Shared scope.
 */
export async function sendDraft(client, messageId) {
  return client.post(`${client.userPath}/messages/${encodeURIComponent(messageId)}/send`, null);
}
