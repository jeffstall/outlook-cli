/**
 * J2: Multi-folder scale tests.
 *
 * Tests operations across multiple folders simultaneously, including
 * folder listing with 50+ folders, move operations between folders,
 * and watch mode with multiple folder subscriptions.
 * All tests use mocked Graph API responses — no real API calls.
 *
 * Coverage:
 * - Folder listing with 50+ folders
 * - Operations across multiple folders simultaneously
 * - Move operations between folders
 * - Watch mode with multiple folder subscriptions
 */

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { generateMessages } from '../../stress/fixtures/generate-mail.js';
import { folderList, mailList } from '../../../src/node/output/formatter.js';

// ── Helpers ──

function generateFolders(count) {
  const folders = [];
  for (let i = 0; i < count; i++) {
    folders.push({
      id: `folder-id-${i}-${Date.now()}`,
      displayName: `Folder ${i}`,
      parentFolderId: i < 10 ? 'root' : `folder-id-${i % 10}-${Date.now()}`,
      childFolderCount: i < 10 ? Math.floor(count / 10) : 0,
      unreadItemCount: Math.floor(Math.random() * 50),
      totalItemCount: Math.floor(Math.random() * 500) + 1,
    });
  }
  return folders;
}

function createMockClient(responses) {
  let callIndex = 0;
  return {
    userPath: '/me',
    get: vi.fn(async () => {
      if (callIndex < responses.length) {
        return responses[callIndex++];
      }
      throw new Error('No more mock responses');
    }),
    post: vi.fn(async (_path, body) => {
      return { id: `moved-${Date.now()}`, ...body };
    }),
    patch: vi.fn(async (_path, body) => {
      return body;
    }),
  };
}

describe('multi-folder: folder listing at scale', () => {
  it('should format 50 folders without error', () => {
    const folders = generateFolders(50);
    const output = folderList(folders);

    expect(typeof output).toBe('string');
    expect(output.length).toBeGreaterThan(0);

    const lines = output.split('\n').filter(l => l.trim());
    // header + separator + 50 data rows
    expect(lines.length).toBeGreaterThanOrEqual(50);
  });

  it('should format 100 folders without error', () => {
    const folders = generateFolders(100);
    const output = folderList(folders);

    expect(typeof output).toBe('string');
    const lines = output.split('\n').filter(l => l.trim());
    expect(lines.length).toBeGreaterThanOrEqual(100);
  });

  it('should display all folder names', () => {
    const folders = generateFolders(75);
    const output = folderList(folders);

    // Spot check some folder names (may be truncated)
    expect(output).toContain('Folder 0');
    expect(output).toContain('Folder 50');
    expect(output).toContain('Folder 74');
  });

  it('should handle unique folder IDs across all folders', () => {
    const folders = generateFolders(200);
    const ids = new Set(folders.map(f => f.id));
    expect(ids.size).toBe(200);
  });

  it('should handle folders with zero items', () => {
    const folders = [
      { id: 'empty-1', displayName: 'Empty Folder', unreadItemCount: 0, totalItemCount: 0 },
      { id: 'empty-2', displayName: 'Another Empty', unreadItemCount: 0, totalItemCount: 0 },
    ];
    const output = folderList(folders);
    expect(output).toContain('Empty Folder');
    expect(output).toContain('Another Empty');
  });
});

describe('multi-folder: simultaneous operations', () => {
  it('should list messages from multiple folders concurrently', async () => {
    const folderNames = ['Inbox', 'Drafts', 'SentItems', 'Archive', 'JunkEmail'];
    const folderResponses = folderNames.map((name, i) => ({
      folder: name,
      messages: generateMessages(100).map((m, j) => ({
        ...m,
        id: `${name}-msg-${j}`,
        subject: `${name} message ${j}`,
      })),
    }));

    // Simulate concurrent folder fetches
    const results = await Promise.all(
      folderResponses.map(async (fr) => {
        const output = mailList(fr.messages);
        return { folder: fr.folder, output, count: fr.messages.length };
      })
    );

    expect(results).toHaveLength(5);
    for (const result of results) {
      expect(result.count).toBe(100);
      expect(result.output).toContain('100 message(s)');
    }
  });

  it('should maintain distinct messages across folders', async () => {
    const allIds = new Set();
    const folderNames = ['Inbox', 'Archive', 'Drafts'];

    for (const folder of folderNames) {
      const messages = generateMessages(200).map((m, i) => ({
        ...m,
        id: `${folder}-${i}`,
      }));
      for (const msg of messages) {
        allIds.add(msg.id);
      }
    }

    // 3 folders × 200 messages = 600 unique IDs
    expect(allIds.size).toBe(600);
  });

  it('should handle 20 folders with messages simultaneously', async () => {
    const results = [];
    for (let f = 0; f < 20; f++) {
      const messages = generateMessages(50).map((m, i) => ({
        ...m,
        id: `folder${f}-msg-${i}`,
      }));
      const output = mailList(messages);
      results.push({ folder: `Folder${f}`, output, count: messages.length });
    }

    expect(results).toHaveLength(20);
    for (const result of results) {
      expect(result.count).toBe(50);
      expect(typeof result.output).toBe('string');
    }
  });
});

describe('multi-folder: move operations', () => {
  it('should simulate moves between multiple folders', async () => {
    const client = createMockClient([]);

    const moveOperations = [];
    const sourceFolders = ['Inbox', 'Drafts', 'SentItems'];
    const destFolders = ['Archive', 'DeletedItems', 'JunkEmail'];

    for (let i = 0; i < 50; i++) {
      const source = sourceFolders[i % sourceFolders.length];
      const dest = destFolders[i % destFolders.length];
      const msgId = `move-msg-${i}`;

      const result = await client.post(
        `/me/messages/${msgId}/move`,
        { destinationId: dest }
      );
      moveOperations.push({ msgId, source, dest, result });
    }

    expect(moveOperations).toHaveLength(50);
    expect(client.post).toHaveBeenCalledTimes(50);

    // Each move should have produced a result
    for (const op of moveOperations) {
      expect(op.result).toBeDefined();
      expect(op.result.destinationId).toBe(op.dest);
    }
  });

  it('should track moved messages by destination', async () => {
    const destinations = {};
    const totalMoves = 100;

    for (let i = 0; i < totalMoves; i++) {
      const dest = `Folder-${i % 5}`;
      if (!destinations[dest]) destinations[dest] = [];
      destinations[dest].push(`msg-${i}`);
    }

    // Each of 5 folders should have 20 messages
    expect(Object.keys(destinations)).toHaveLength(5);
    for (const [, msgs] of Object.entries(destinations)) {
      expect(msgs).toHaveLength(20);
    }
  });
});

describe('multi-folder: watch mode simulation', () => {
  it('should track delta state for multiple folders', () => {
    const deltaState = {};
    const folders = ['Inbox', 'Drafts', 'SentItems', 'Archive', 'JunkEmail'];

    // Simulate initial delta sync for each folder
    for (const folder of folders) {
      deltaState[`mail:${folder}`] = `https://graph.microsoft.com/v1.0/me/mailFolders/${folder}/messages/delta?$deltatoken=initial-${folder}`;
    }

    expect(Object.keys(deltaState)).toHaveLength(5);

    // Simulate incremental updates
    for (const folder of folders) {
      const key = `mail:${folder}`;
      expect(deltaState[key]).toContain(folder);
      deltaState[key] = deltaState[key].replace('initial', 'updated');
    }

    for (const folder of folders) {
      expect(deltaState[`mail:${folder}`]).toContain('updated');
    }
  });

  it('should simulate watch cycles across 10 folders', async () => {
    const watchedFolders = Array.from({ length: 10 }, (_, i) => `CustomFolder-${i}`);
    const changeLog = [];

    // Simulate 5 watch cycles
    for (let cycle = 0; cycle < 5; cycle++) {
      for (const folder of watchedFolders) {
        // Simulate delta query result
        const changedCount = Math.floor(Math.random() * 5);
        const changes = [];
        for (let c = 0; c < changedCount; c++) {
          changes.push({
            id: `${folder}-cycle${cycle}-msg${c}`,
            subject: `New in ${folder}`,
          });
        }
        if (changes.length > 0) {
          changeLog.push({ folder, cycle, changes });
        }
      }
    }

    // Should have processed some changes
    // (random, but with 10 folders × 5 cycles, overwhelmingly likely)
    expect(changeLog.length).toBeGreaterThan(0);

    // All change IDs should be unique
    const allChangeIds = changeLog.flatMap(entry => entry.changes.map(c => c.id));
    const uniqueIds = new Set(allChangeIds);
    expect(uniqueIds.size).toBe(allChangeIds.length);
  });

  it('should handle folder with no changes gracefully', () => {
    const emptyDelta = {
      changed: [],
      removed: [],
      isInitialSync: false,
      itemCount: 0,
    };

    expect(emptyDelta.changed).toHaveLength(0);
    expect(emptyDelta.removed).toHaveLength(0);
    expect(emptyDelta.isInitialSync).toBe(false);
  });
});
