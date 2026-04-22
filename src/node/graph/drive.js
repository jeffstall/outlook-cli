/**
 * OneDrive Graph API wrappers.
 *
 * Provides file operations for the OneDrive account paired with the authenticated Outlook
 * account. Uses the same GraphClient as mail/calendar.
 *
 * Graph API endpoints:
 * - List files:    GET /me/drive/root/children  (or /root:/{path}:/children)
 * - Upload small:  PUT /me/drive/root:/{path}:/content  (< 4MB)
 * - Download:      GET /me/drive/items/{id}/content
 * - Create folder: POST /me/drive/root/children
 * - Share link:    POST /me/drive/items/{id}/createLink
 *
 * Permissions required:
 * - Files.Read      — list, download (read-only accounts)
 * - Files.ReadWrite — upload, create folders, share links
 *
 * DESIGN: File paths use the colon syntax (/root:/{path}:/) which lets users specify
 * human-readable paths. Item IDs are used for downloads and sharing links since they're stable
 * across renames.
 *
 * SIZE LIMITS:
 * - Inline upload (PUT ...:/content): max 4MB. This is a Graph API hard limit. Exceeding it
 *   returns 413. For larger files, use createUploadSession() with chunked PUT requests (not yet
 *   implemented in this CLI).
 * - Download: no size limit — content is streamed via the `raw: true` option.
 *
 * SHARING LINK SCOPES:
 * - "organization": Link works for anyone in the same Azure AD tenant (default). Chosen as
 *   default because it's the least-privilege option for enterprise use.
 * - "anonymous": Link works for anyone with the URL (no sign-in required).
 *   Must be explicitly requested via --scope anonymous.
 */

const DRIVE_ITEM_FIELDS = 'id,name,size,lastModifiedDateTime,folder,file,webUrl';

/**
 * List files in a folder.
 *
 * @param {Object} client - GraphClient instance
 * @param {string} [folderPath] - Path relative to drive root (e.g., "Documents/Reports")
 * @param {Object} [options] - Query options
 * @param {number} [options.top] - Max items to return (default 50)
 * @returns {Promise<{items: Array, nextLink: string|null}>}
 */
export async function listFiles(client, folderPath, options = {}) {
  const top = options.top || 50;
  let path;

  if (!folderPath || folderPath === '/' || folderPath === '') {
    path = `${client.userPath}/drive/root/children`;
  } else {
    // Normalize path: remove leading/trailing slashes
    const normalized = folderPath.replace(/^\/+|\/+$/g, '');
    path = `${client.userPath}/drive/root:/${encodeURIComponent(normalized)}:/children`;
  }

  path += `?$top=${top}&$select=${DRIVE_ITEM_FIELDS}`;

  const response = await client.get(path);
  return {
    items: response.value || [],
    nextLink: response['@odata.nextLink'] || null,
  };
}

/**
 * Upload a file to OneDrive (< 4MB inline upload).
 *
 * For files > 4MB, use createUploadSession() instead.
 *
 * @param {Object} client - GraphClient instance
 * @param {string} remotePath - Destination path (e.g., "Documents/report.pdf")
 * @param {Buffer|string} content - File content
 * @param {string} [contentType] - MIME type (default: application/octet-stream)
 * @returns {Promise<Object>} Created file metadata
 */
export async function uploadFile(client, remotePath, content, contentType) {
  const normalized = remotePath.replace(/^\/+|\/+$/g, '');
  const path = `${client.userPath}/drive/root:/${encodeURIComponent(normalized)}:/content`;
  return client.put(path, content, {
    'Content-Type': contentType || 'application/octet-stream',
  });
}

/**
 * Download a file by item ID.
 *
 * @param {Object} client - GraphClient instance
 * @param {string} itemId - OneDrive item ID
 * @returns {Promise<{content: Buffer, contentType: string}>}
 */
export async function downloadFile(client, itemId) {
  const path = `${client.userPath}/drive/items/${encodeURIComponent(itemId)}/content`;
  return client.get(path, { raw: true });
}

/**
 * Get file metadata by item ID.
 *
 * @param {Object} client - GraphClient instance
 * @param {string} itemId - OneDrive item ID
 * @returns {Promise<Object>} File metadata
 */
export async function getFileMetadata(client, itemId) {
  const path = `${client.userPath}/drive/items/${encodeURIComponent(itemId)}?$select=${DRIVE_ITEM_FIELDS}`;
  return client.get(path);
}

/**
 * Create a folder in OneDrive.
 *
 * @param {Object} client - GraphClient instance
 * @param {string} name - Folder name
 * @param {string} [parentPath] - Parent folder path (default: root)
 * @returns {Promise<Object>} Created folder metadata
 */
export async function createFolder(client, name, parentPath) {
  let path;
  if (!parentPath || parentPath === '/' || parentPath === '') {
    path = `${client.userPath}/drive/root/children`;
  } else {
    const normalized = parentPath.replace(/^\/+|\/+$/g, '');
    path = `${client.userPath}/drive/root:/${encodeURIComponent(normalized)}:/children`;
  }

  // conflictBehavior: "rename" appends a number suffix (e.g., "Reports (1)") if a folder with
  // the same name already exists. This prevents accidental overwrites and is safer than "fail"
  // (which throws) or "replace".
  return client.post(path, {
    name,
    folder: {},
    '@microsoft.graph.conflictBehavior': 'rename',
  });
}

/**
 * Create a sharing link for a file.
 *
 * @param {Object} client - GraphClient instance
 * @param {string} itemId - OneDrive item ID
 * @param {Object} [options] - Link options
 * @param {string} [options.type] - Link type: "view" (read) or "edit" (read-write)
 * @param {string} [options.scope] - Link scope: "anonymous" or "organization"
 * @returns {Promise<Object>} Sharing link details
 */
export async function createShareLink(client, itemId, options = {}) {
  const path = `${client.userPath}/drive/items/${encodeURIComponent(itemId)}/createLink`;
  return client.post(path, {
    type: options.type || 'view',
    scope: options.scope || 'organization',
  });
}

/**
 * Search for files in OneDrive.
 *
 * @param {Object} client - GraphClient instance
 * @param {string} query - Search query
 * @param {Object} [options] - Search options
 * @param {number} [options.top] - Max results (default 25)
 * @returns {Promise<{items: Array, nextLink: string|null}>}
 */
export async function searchFiles(client, query, options = {}) {
  const top = options.top || 25;
  const path = `${client.userPath}/drive/root/search(q='${encodeURIComponent(query)}')?$top=${top}&$select=${DRIVE_ITEM_FIELDS}`;
  const response = await client.get(path);
  return {
    items: response.value || [],
    nextLink: response['@odata.nextLink'] || null,
  };
}
