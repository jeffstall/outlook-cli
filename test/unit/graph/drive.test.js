/**
 * Unit tests for OneDrive Graph API module (src/node/graph/drive.js).
 *
 * Tests cover:
 * - listFiles: root listing, subfolder listing, pagination options
 * - uploadFile: small file upload, content type handling
 * - downloadFile: binary download via raw response
 * - getFileMetadata: item metadata retrieval
 * - createFolder: folder creation at root and subpath
 * - createShareLink: sharing link creation with options
 * - searchFiles: file search by query
 * - Delegate access: all operations prepend userPath correctly
 * - Error handling: 404, 403, permission denied
 *
 * MOCK STRATEGY: The GraphClient is mocked to return pre-built responses.
 * No real network calls are made. The tests verify that the correct Graph
 * API paths and request bodies are sent to the client methods.
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import {
  listFiles,
  uploadFile,
  downloadFile,
  getFileMetadata,
  createFolder,
  createShareLink,
  searchFiles,
} from '../../../src/node/graph/drive.js';

/**
 * Creates a mock GraphClient with configurable userPath.
 * Each HTTP method (get, post, put) is a vitest mock function.
 */
function createMockClient(userPath = '/me') {
  return {
    userPath,
    get: vi.fn(),
    post: vi.fn(),
    put: vi.fn(),
    patch: vi.fn(),
    delete: vi.fn(),
  };
}

describe('OneDrive Graph API — drive.js', () => {

  // ─── listFiles ───────────────────────────────────────────────────

  describe('listFiles', () => {
    // WHY: Validates the baseline path construction for root-level listing
    // (/me/drive/root/children) and the default pagination limit ($top=50).
    // If this fails, every listFiles call builds the wrong Graph API URL.
    it('should list root folder with default options', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({
        value: [
          { id: 'item1', name: 'Documents', folder: {}, size: 0 },
          { id: 'item2', name: 'report.pdf', file: {}, size: 1024 },
        ],
      });

      const result = await listFiles(client);

      // Verify correct API path (root children, default top=50)
      expect(client.get).toHaveBeenCalledOnce();
      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain('/me/drive/root/children');
      expect(callPath).toContain('$top=50');

      // Verify returned items
      expect(result.items).toHaveLength(2);
      expect(result.items[0].name).toBe('Documents');
      expect(result.nextLink).toBeNull();
    });

    // WHY: OneDrive uses colon syntax for path-based access
    // (/drive/root:/path:/children). The forward slash inside the subfolder
    // path must be URL-encoded (%2F) so Graph treats it as a single path
    // segment, not a REST route separator. If this fails, subfolder
    // navigation silently hits the wrong endpoint.
    it('should list subfolder by path', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({ value: [] });

      await listFiles(client, 'Documents/Reports');

      const callPath = client.get.mock.calls[0][0];
      // Path should use colon syntax for named path access
      expect(callPath).toContain('/me/drive/root:/Documents%2FReports:/children');
    });

    // WHY: Graph API returns @odata.nextLink for paged result sets.
    // listFiles must surface this link so callers can fetch subsequent
    // pages. If this fails, large folders are silently truncated.
    it('should forward pagination nextLink', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({
        value: [{ id: 'item1', name: 'file.txt' }],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/next-page',
      });

      const result = await listFiles(client, '/');
      expect(result.nextLink).toBe('https://graph.microsoft.com/v1.0/next-page');
    });

    // WHY: Callers need to control page size for performance or UI
    // constraints. Verifies that the $top query parameter is wired
    // through correctly instead of always using the default of 50.
    it('should use custom top parameter', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({ value: [] });

      await listFiles(client, '/', { top: 10 });

      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain('$top=10');
    });

    // WHY: An empty Graph response ({ value: [] }) is a valid edge case,
    // not an error. If this fails, empty folders may throw or return a
    // malformed result instead of a clean empty array.
    it('should handle empty folder', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({ value: [] });

      const result = await listFiles(client);
      expect(result.items).toHaveLength(0);
      expect(result.nextLink).toBeNull();
    });

    // WHY: Delegate access (--as flag) must prepend /users/{email}
    // instead of /me so Graph routes the request to the delegated
    // mailbox's OneDrive. If this fails, delegate users always hit
    // their own drive instead of the shared one.
    it('should use delegate userPath for shared drives', async () => {
      const client = createMockClient('/users/delegate%40example.com');
      client.get.mockResolvedValue({ value: [] });

      await listFiles(client);

      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain('/users/delegate%40example.com/drive/root/children');
    });
  });

  // ─── uploadFile ──────────────────────────────────────────────────

  describe('uploadFile', () => {
    // WHY: Upload uses PUT to the colon-syntax content endpoint
    // (/drive/root:/path:/content). The path must be URL-encoded so
    // slashes in the filename don't create spurious route segments.
    // If this fails, uploads silently write to the wrong location.
    it('should upload a file to specified path', async () => {
      const client = createMockClient();
      client.put.mockResolvedValue({ id: 'new-item', name: 'test.txt', size: 13 });

      const content = Buffer.from('Hello, world!');
      const result = await uploadFile(client, 'Documents/test.txt', content);

      expect(client.put).toHaveBeenCalledOnce();
      const callPath = client.put.mock.calls[0][0];
      expect(callPath).toContain('/me/drive/root:/Documents%2Ftest.txt:/content');
      expect(result.name).toBe('test.txt');
    });

    // WHY: Graph uses the Content-Type header to set the file's MIME
    // type on OneDrive. If the caller-specified type isn't forwarded,
    // files are stored with the wrong type and may not preview or
    // open correctly in SharePoint/OneDrive web UI.
    it('should pass custom content type', async () => {
      const client = createMockClient();
      client.put.mockResolvedValue({ id: 'img1', name: 'photo.png' });

      await uploadFile(client, 'photo.png', Buffer.from('png-data'), 'image/png');

      const headers = client.put.mock.calls[0][2];
      expect(headers['Content-Type']).toBe('image/png');
    });

    // WHY: When no content type is specified, the fallback must be
    // application/octet-stream (generic binary). If this fails, uploads
    // without an explicit type may send an undefined or empty
    // Content-Type header, which Graph API rejects.
    it('should default to application/octet-stream content type', async () => {
      const client = createMockClient();
      client.put.mockResolvedValue({ id: 'f1' });

      await uploadFile(client, 'data.bin', Buffer.from('binary'));

      const headers = client.put.mock.calls[0][2];
      expect(headers['Content-Type']).toBe('application/octet-stream');
    });
  });

  // ─── downloadFile ────────────────────────────────────────────────

  describe('downloadFile', () => {
    // WHY: Download must use the /content endpoint with raw:true so
    // GraphClient returns the binary stream instead of a JSON wrapper.
    // If raw is missing, binary files are corrupted by JSON parsing.
    it('should download a file by item ID', async () => {
      const client = createMockClient();
      const fileContent = Buffer.from('file contents here');
      client.get.mockResolvedValue(fileContent);

      const result = await downloadFile(client, 'item-id-123');

      expect(client.get).toHaveBeenCalledOnce();
      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain('/me/drive/items/item-id-123/content');

      // Verify the raw option is passed
      const callOptions = client.get.mock.calls[0][1];
      expect(callOptions.raw).toBe(true);
    });

    // WHY: Item IDs from Graph may contain characters (+, /, =) that
    // are significant in URLs. They must be percent-encoded to avoid
    // the server misinterpreting them as path delimiters or query
    // parameters. If this fails, downloads of items with special-char
    // IDs return 404 or the wrong file.
    it('should encode special characters in item ID', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue(Buffer.from(''));

      await downloadFile(client, 'id+with/special=chars');

      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain('id%2Bwith%2Fspecial%3Dchars');
    });
  });

  // ─── getFileMetadata ─────────────────────────────────────────────

  describe('getFileMetadata', () => {
    // WHY: Metadata retrieval uses /drive/items/{id} and must return
    // the full item envelope (name, size, timestamps, MIME type).
    // If this fails, commands that inspect file properties before
    // downloading or displaying will get incomplete data.
    it('should return file metadata', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({
        id: 'item-42',
        name: 'report.xlsx',
        size: 50000,
        lastModifiedDateTime: '2025-01-15T10:30:00Z',
        file: { mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
      });

      const result = await getFileMetadata(client, 'item-42');

      expect(result.name).toBe('report.xlsx');
      expect(result.size).toBe(50000);
      expect(client.get.mock.calls[0][0]).toContain('/me/drive/items/item-42');
    });
  });

  // ─── createFolder ────────────────────────────────────────────────

  describe('createFolder', () => {
    // WHY: Folder creation POSTs to /drive/root/children with a body
    // that includes { folder: {} } and conflictBehavior:"rename". The
    // rename policy prevents accidental overwrites when a folder with
    // the same name already exists. If this fails, duplicate folder
    // names either error out or silently merge contents.
    it('should create a folder at root', async () => {
      const client = createMockClient();
      client.post.mockResolvedValue({ id: 'new-folder', name: 'Reports', folder: {} });

      const result = await createFolder(client, 'Reports');

      expect(client.post).toHaveBeenCalledOnce();
      const callPath = client.post.mock.calls[0][0];
      expect(callPath).toContain('/me/drive/root/children');

      const body = client.post.mock.calls[0][1];
      expect(body.name).toBe('Reports');
      expect(body.folder).toEqual({});
      expect(body['@microsoft.graph.conflictBehavior']).toBe('rename');
    });

    // WHY: Creating a folder inside a subfolder uses the same colon
    // syntax as listFiles (/drive/root:/parent:/children) with
    // URL-encoded slashes. If the parent path encoding is wrong, the
    // folder is created at root or Graph returns a 400 error.
    it('should create a folder under a parent path', async () => {
      const client = createMockClient();
      client.post.mockResolvedValue({ id: 'sub-folder', name: 'Q1' });

      await createFolder(client, 'Q1', 'Documents/Reports');

      const callPath = client.post.mock.calls[0][0];
      expect(callPath).toContain('/me/drive/root:/Documents%2FReports:/children');
    });
  });

  // ─── createShareLink ─────────────────────────────────────────────

  describe('createShareLink', () => {
    // WHY: The default share link must be scoped to "organization"
    // with type "view" — the least-privilege option that doesn't
    // expose files externally. If defaults change, users may
    // accidentally create anonymous or edit-capable links.
    it('should create an organization view link by default', async () => {
      const client = createMockClient();
      client.post.mockResolvedValue({
        link: { webUrl: 'https://share.example.com/link1', type: 'view', scope: 'organization' },
      });

      const result = await createShareLink(client, 'item-99');

      const body = client.post.mock.calls[0][1];
      expect(body.type).toBe('view');
      expect(body.scope).toBe('organization');
      expect(result.link.webUrl).toBe('https://share.example.com/link1');
    });

    // WHY: Callers must be able to override the defaults to create
    // edit-capable or anonymous links when explicitly requested.
    // If option forwarding is broken, all share links are identical
    // regardless of caller intent.
    it('should support edit link with anonymous scope', async () => {
      const client = createMockClient();
      client.post.mockResolvedValue({
        link: { webUrl: 'https://share.example.com/edit1' },
      });

      await createShareLink(client, 'item-99', { type: 'edit', scope: 'anonymous' });

      const body = client.post.mock.calls[0][1];
      expect(body.type).toBe('edit');
      expect(body.scope).toBe('anonymous');
    });
  });

  // ─── searchFiles ──────────────────────────────────────────────────

  describe('searchFiles', () => {
    // WHY: Search uses the Graph search(q='...') function endpoint
    // with a default $top=25. Validates both the query embedding in
    // the URL and the default page size. If this fails, search either
    // sends a malformed query or returns an unexpected number of hits.
    it('should search with query and default top', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({
        value: [
          { id: 's1', name: 'budget-2025.xlsx', size: 25000 },
          { id: 's2', name: 'budget-2024.xlsx', size: 22000 },
        ],
      });

      const result = await searchFiles(client, 'budget');

      expect(result.items).toHaveLength(2);
      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain("search(q='budget')");
      expect(callPath).toContain('$top=25');
    });

    // WHY: Search terms with spaces and ampersands must be
    // percent-encoded so they are treated as literal query text, not
    // URL delimiters. If encoding is skipped, "Q1 report & notes"
    // truncates at the ampersand and searches only for "Q1 report".
    it('should encode special characters in search query', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({ value: [] });

      await searchFiles(client, 'Q1 report & notes');

      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain('Q1%20report%20%26%20notes');
    });

    // WHY: Confirms that the search $top parameter is wired through
    // from caller options. If ignored, callers cannot limit result
    // counts, leading to unnecessarily large responses.
    it('should use custom top parameter', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({ value: [] });

      await searchFiles(client, 'test', { top: 5 });

      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain('$top=5');
    });
  });

  // ─── Error handling ──────────────────────────────────────────────

  describe('error handling', () => {
    // WHY: A 404 from Graph means the folder path doesn't exist.
    // The error must propagate so the CLI can show a clear "not found"
    // message. If swallowed, users see an empty list instead of
    // learning they mistyped the path.
    it('should propagate 404 from listFiles', async () => {
      const client = createMockClient();
      client.get.mockRejectedValue(new Error('404: Resource not found'));

      await expect(listFiles(client, 'nonexistent-folder'))
        .rejects.toThrow('404');
    });

    // WHY: A 403 on upload means the account lacks write permissions
    // (e.g., delegate with read-only access). This must surface so
    // the user knows to request elevated permissions rather than
    // retrying a permanently forbidden operation.
    it('should propagate 403 from uploadFile on read-only account', async () => {
      const client = createMockClient();
      client.put.mockRejectedValue(new Error('403: Insufficient privileges'));

      await expect(uploadFile(client, 'test.txt', Buffer.from('data')))
        .rejects.toThrow('403');
    });

    // WHY: Download of a deleted or non-existent item must throw
    // rather than returning an empty buffer. If errors are swallowed,
    // the CLI silently writes a zero-byte file, corrupting the
    // user's local copy.
    it('should propagate download errors', async () => {
      const client = createMockClient();
      client.get.mockRejectedValue(new Error('404: Item does not exist'));

      await expect(downloadFile(client, 'deleted-item'))
        .rejects.toThrow('404');
    });
  });
});
