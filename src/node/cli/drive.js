/**
 * OneDrive CLI commands — list, upload, download, search files.
 *
 * These commands manage files on the OneDrive account paired with the
 * authenticated Outlook account. Uses the same authentication and
 * account system as mail and calendar commands.
 *
 * PERMISSIONS:
 * - Files.Read: list, download, search (works on read-only accounts)
 * - Files.ReadWrite: upload, create folders, share links
 *
 * The write-guard in security/write-guard.js blocks upload/create operations
 * on read-only accounts at the CLI level, and the scope restriction at the
 * token level prevents the Graph API call from succeeding even if the guard
 * is bypassed.
 */

import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as driveApi from '../graph/drive.js';
import { output, resolveFormat } from '../output/render.js';
import { assertWriteAllowed } from '../security/write-guard.js';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { basename, join } from 'node:path';

/** Format byte count as human-readable file size. */
function formatFileSize(bytes) {
  if (!bytes || bytes === 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(1)} GB`;
}

/**
 * Build a GraphClient from the global CLI options.
 */
async function buildClient(globalOpts) {
  const account = resolveAccount(globalOpts.account);
  const client = await createGraphClient({
    account: account.alias,
    delegateFor: globalOpts.as,
  });
  return { client, account };
}

/**
 * Register the `drive` command group on the provided Commander program.
 *
 * @param {import('commander').Command} program - The root Commander program
 */
export function registerDriveCommands(program) {
  const drive = program
    .command('drive')
    .description('OneDrive file operations');

  // drive list [path]
  drive
    .command('list [path]')
    .description('List files and folders')
    .option('--top <n>', 'max items to return', '50')
    .action(async (path, options) => {
      const globalOpts = program.opts();
      const { client } = await buildClient(globalOpts);
      const result = await driveApi.listFiles(client, path || '/', {
        top: parseInt(options.top),
      });

      // Format for display
      if (globalOpts.format === 'json' || globalOpts.json) {
        await output(result.items, 'driveList', globalOpts);
      } else {
        // Text format: table with name, size, type, modified
        const lines = [''];
        lines.push('  Name                                    Size        Type      Modified');
        lines.push('  ' + '─'.repeat(75));
        for (const item of result.items) {
          const name = (item.name || '').padEnd(40).slice(0, 40);
          const size = item.folder ? '—' : formatFileSize(item.size);
          const type = item.folder ? '📁 Folder' : '📄 File  ';
          const modified = item.lastModifiedDateTime
            ? new Date(item.lastModifiedDateTime).toLocaleDateString()
            : '—';
          lines.push(`  ${name} ${size.padStart(10)}  ${type}  ${modified}`);
        }
        lines.push(`\n  ${result.items.length} item(s)`);
        if (result.nextLink) lines.push('  (more items available — increase --top)');
        console.log(lines.join('\n'));
      }
    });

  // drive upload <localFile> [remotePath]
  drive
    .command('upload <localFile> [remotePath]')
    .description('Upload a file to OneDrive')
    .action(async (localFile, remotePath, options) => {
      const globalOpts = program.opts();
      const { client, account } = await buildClient(globalOpts);
      assertWriteAllowed(account.alias, 'upload file');

      const content = readFileSync(localFile);
      if (content.length > 4 * 1024 * 1024) {
        console.error('Error: File exceeds 4MB. Large file upload sessions are not yet supported.');
        process.exit(1);
      }

      const dest = remotePath || basename(localFile);
      const result = await driveApi.uploadFile(client, dest, content);
      console.log(`✓ Uploaded: ${dest} (${formatFileSize(content.length)})`);
      if (globalOpts.format === 'json' || globalOpts.json) {
        await output(result, 'generic', globalOpts);
      }
    });

  // drive download <itemId> [localPath]
  drive
    .command('download <itemId> [localPath]')
    .description('Download a file from OneDrive')
    .option('--output-dir <dir>', 'output directory', '.')
    .action(async (itemId, localPath, options) => {
      const globalOpts = program.opts();
      const { client } = await buildClient(globalOpts);

      // Get metadata first to know the filename
      const meta = await driveApi.getFileMetadata(client, itemId);
      const filename = localPath || meta.name || 'download';
      const outputDir = options.outputDir || '.';

      mkdirSync(outputDir, { recursive: true });
      const fullPath = join(outputDir, filename);

      const response = await driveApi.downloadFile(client, itemId);
      writeFileSync(fullPath, response);
      console.log(`✓ Downloaded: ${fullPath} (${formatFileSize(meta.size)})`);
    });

  // drive search <query>
  drive
    .command('search <query>')
    .description('Search for files')
    .option('--top <n>', 'max results', '25')
    .action(async (query, options) => {
      const globalOpts = program.opts();
      const { client } = await buildClient(globalOpts);
      const result = await driveApi.searchFiles(client, query, {
        top: parseInt(options.top),
      });

      if (globalOpts.format === 'json' || globalOpts.json) {
        await output(result.items, 'driveList', globalOpts);
      } else {
        console.log(`\n  ${result.items.length} result(s) for "${query}":\n`);
        for (const item of result.items) {
          const size = item.folder ? 'folder' : formatFileSize(item.size);
          console.log(`  ${item.name} (${size})`);
          if (item.webUrl) console.log(`    ${item.webUrl}`);
        }
      }
    });

  // drive mkdir <name> [parentPath]
  drive
    .command('mkdir <name> [parentPath]')
    .description('Create a folder')
    .action(async (name, parentPath) => {
      const globalOpts = program.opts();
      const { client, account } = await buildClient(globalOpts);
      assertWriteAllowed(account.alias, 'create folder');

      const result = await driveApi.createFolder(client, name, parentPath);
      console.log(`✓ Created folder: ${name}`);
      if (globalOpts.format === 'json' || globalOpts.json) {
        await output(result, 'generic', globalOpts);
      }
    });

  // drive share <itemId>
  drive
    .command('share <itemId>')
    .description('Create a sharing link')
    .option('--type <type>', 'link type: view or edit', 'view')
    .option('--scope <scope>', 'link scope: anonymous or organization', 'organization')
    .action(async (itemId, options) => {
      const globalOpts = program.opts();
      const { client, account } = await buildClient(globalOpts);
      assertWriteAllowed(account.alias, 'create sharing link');

      const result = await driveApi.createShareLink(client, itemId, {
        type: options.type,
        scope: options.scope,
      });

      const link = result?.link?.webUrl || result?.link?.webURL || '(no URL returned)';
      console.log(`✓ Sharing link (${options.type}): ${link}`);
      if (globalOpts.format === 'json' || globalOpts.json) {
        await output(result, 'generic', globalOpts);
      }
    });

  return drive;
}
