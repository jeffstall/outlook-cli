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

    it('should list subfolder by path', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({ value: [] });

      await listFiles(client, 'Documents/Reports');

      const callPath = client.get.mock.calls[0][0];
      // Path should use colon syntax for named path access
      expect(callPath).toContain('/me/drive/root:/Documents%2FReports:/children');
    });

    it('should forward pagination nextLink', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({
        value: [{ id: 'item1', name: 'file.txt' }],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/next-page',
      });

      const result = await listFiles(client, '/');
      expect(result.nextLink).toBe('https://graph.microsoft.com/v1.0/next-page');
    });

    it('should use custom top parameter', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({ value: [] });

      await listFiles(client, '/', { top: 10 });

      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain('$top=10');
    });

    it('should handle empty folder', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({ value: [] });

      const result = await listFiles(client);
      expect(result.items).toHaveLength(0);
      expect(result.nextLink).toBeNull();
    });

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

    it('should pass custom content type', async () => {
      const client = createMockClient();
      client.put.mockResolvedValue({ id: 'img1', name: 'photo.png' });

      await uploadFile(client, 'photo.png', Buffer.from('png-data'), 'image/png');

      const headers = client.put.mock.calls[0][2];
      expect(headers['Content-Type']).toBe('image/png');
    });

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

    it('should encode special characters in search query', async () => {
      const client = createMockClient();
      client.get.mockResolvedValue({ value: [] });

      await searchFiles(client, 'Q1 report & notes');

      const callPath = client.get.mock.calls[0][0];
      expect(callPath).toContain('Q1%20report%20%26%20notes');
    });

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
    it('should propagate 404 from listFiles', async () => {
      const client = createMockClient();
      client.get.mockRejectedValue(new Error('404: Resource not found'));

      await expect(listFiles(client, 'nonexistent-folder'))
        .rejects.toThrow('404');
    });

    it('should propagate 403 from uploadFile on read-only account', async () => {
      const client = createMockClient();
      client.put.mockRejectedValue(new Error('403: Insufficient privileges'));

      await expect(uploadFile(client, 'test.txt', Buffer.from('data')))
        .rejects.toThrow('403');
    });

    it('should propagate download errors', async () => {
      const client = createMockClient();
      client.get.mockRejectedValue(new Error('404: Item does not exist'));

      await expect(downloadFile(client, 'deleted-item'))
        .rejects.toThrow('404');
    });
  });
});
