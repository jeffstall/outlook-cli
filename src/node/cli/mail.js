/**
 * Mail CLI commands — inbox, read, search, draft, reply, forward, send, etc.
 *
 * DELEGATE ACCESS: The --as global flag enables send-on-behalf-of access. When --as is specified,
 * buildClient() resolves the alias to an email and passes it as delegateFor to createGraphClient,
 * which sets userPath to "/users/{email}" instead of "/me". This routes all Graph API calls
 * through the delegate's mailbox.
 *
 * MAIL SEND SAFETY GATE: The `mail send` command intentionally REQUIRES --as. Direct sending from
 * your own account is disabled for safety — this prevents accidental sends from automation scripts.
 * The rationale: drafts are safe to create (they can be deleted), but sends are irreversible.
 *
 * CONFIRMATION FLOW: Write operations (draft, reply, forward, send, move) show a confirmation
 * prompt before executing. Confirmations are skipped when:
 *   - --yes flag is set (for scripting)
 *   - --output flag is set (output is going to a file, not interactive)
 *   - Format is not "text" (JSON/markdown/html imply non-interactive use)
 */

import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as mailApi from '../graph/mail.js';
import { output, resolveFormat } from '../output/render.js';
import { loadInput, mergeInput, resolveBody } from '../input.js';
import { resolveAlias } from '../contacts/aliases.js';
import { saveResultIds, resolveId } from '../output/last-results.js';
import { savePageState, getPageState } from '../output/page-state.js';
import { createInterface } from 'readline';
import { assertWriteAllowed } from '../security/write-guard.js';
import { createRedactor } from '../security/redactor.js';
import { extractLatestReply } from '../output/reply-extract.js';

/** Format byte count as human-readable file size (e.g., "2.4 MB"). */
function formatFileSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(1)} GB`;
}

/**
 * Prompt the user for yes/no confirmation. Returns true if user typed y/yes.
 * Uses readline to avoid blocking stdin for the rest of the process.
 */
function confirm(question) {
  const rl = createInterface({ input: process.stdin, output: process.stdout });
  return new Promise((resolve) => {
    rl.question(`${question} (y/N) `, (answer) => {
      rl.close();
      resolve(answer.toLowerCase() === 'y' || answer.toLowerCase() === 'yes');
    });
  });
}

/**
 * Resolve a single recipient token, handling the special "me" keyword.
 *
 * Resolution order:
 *   1. Contains "@" → literal email address
 *   2. "me" keyword → current account's email (requires accountEmail)
 *   3. Alias lookup → ~/.outlook-cli/aliases.json
 *
 * The "me" keyword is resolved here (not in generic alias resolution) because it depends on
 * account context — which account is active via --account flag.
 */
function resolveRecipientToken(token, accountEmail) {
  const trimmed = token.trim();
  if (trimmed.includes('@')) return trimmed;

  if (trimmed.toLowerCase() === 'me') {
    if (accountEmail) return accountEmail;
    throw new Error(
      '"me" cannot be resolved — no email on file for this account. ' +
      'Run `outlook-cli auth login` first, or use a full email address.'
    );
  }

  return resolveAlias(trimmed);
}

/**
 * Parse recipients from CLI string or JSON array into Graph API format.
 *
 * Each recipient token is resolved through the alias system — if a token contains "@" it's treated
 * as an email; otherwise it's looked up as an alias. This lets users write `--to fred,jane`
 * instead of full email addresses. The special keyword "me" resolves to the current account's
 * email.
 *
 * @param {string|Array} value - Comma-separated string or array of email/alias tokens
 * @param {string} [accountEmail] - Email of the active account (for "me" resolution)
 * @returns {Array<{emailAddress:{address:string}}>} Graph API recipient objects
 */
function parseRecipients(value, accountEmail) {
  if (!value) return [];
  if (Array.isArray(value)) {
    return value.map(a => {
      const resolved = resolveRecipientToken(a, accountEmail);
      return { emailAddress: { address: resolved } };
    });
  }

  // String path: split on comma, resolve each token, then convert
  return value.split(',').map(token => {
    const resolved = resolveRecipientToken(token, accountEmail);
    return { emailAddress: { address: resolved.trim() } };
  });
}

/**
 * Determine whether a write command should show a confirmation prompt.
 *
 * Skips confirmation when:
 *   - --yes flag is present (explicit opt-out)
 *   - --output flag is present (non-interactive file output)
 *   - format is not "text" (JSON/markdown/html imply scripted usage)
 */
function needsConfirmation(globalOpts, opts) {
  if (opts.yes) return false;
  if (globalOpts.output) return false;
  return resolveFormat(globalOpts) === 'text';
}

/**
 * Build a Graph API client for the current account, with optional delegate access.
 *
 * Returns both the client and account email so callers can resolve "me" keyword.
 *
 * Order of operations:
 *   1. Resolve --as alias to an email address (if delegate mode)
 *   2. Resolve account alias to account config (clientId, tenantId, etc.)
 *   3. Create a Graph client with the appropriate userPath ("/me" or "/users/{email}")
 */
async function buildClient(globalOpts) {
  const delegateFor = globalOpts.as ? resolveAlias(globalOpts.as) : undefined;
  const { account, alias } = await resolveAccount(globalOpts.account);
  const client = await createGraphClient(alias, account, { delegateFor });
  return { client, accountEmail: account.email, accountAlias: alias };
}

export function registerMailCommands(program) {
  const mail = new Command('mail').description('Email operations');

  // ── Read commands ──────────────────────────────────────

  mail
    .command('inbox')
    .description('List inbox messages')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--top <n>', 'number of messages')
    .option('--skip <n>', 'skip first N messages (for pagination)')
    .option('--page <direction>', 'page navigation: next or prev')
    .option('--unread', 'show unread only')
    .option('--folder <name>', 'folder name (default: Inbox)')
    .option('--redact', 'redact PII from subject and preview')
    .action(async (options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        top: options.top, skip: options.skip, page: options.page,
        unread: options.unread, folder: options.folder,
      });

      const { client, accountAlias } = await buildClient(globalOpts);
      const top = parseInt(opts.top || '25');
      let skip = parseInt(opts.skip || '0');

      // Handle --page next/prev using saved cursor state
      if (opts.page) {
        const saved = getPageState('mail-inbox');
        if (opts.page === 'next') {
          if (!saved || !saved.nextLink) {
            console.error('No more pages. You are at the last page of results.');
            process.exit(1);
          }
          skip = saved.currentSkip + saved.top;
        } else if (opts.page === 'prev') {
          if (!saved || saved.currentSkip <= 0) {
            console.error('Already at the first page.');
            process.exit(1);
          }
          skip = Math.max(0, saved.currentSkip - saved.top);
        } else {
          console.error(`Invalid --page value: "${opts.page}". Use "next" or "prev".`);
          process.exit(1);
        }
      }

      const result = await mailApi.listMessages(client, {
        folder: opts.folder || 'Inbox',
        top,
        skip,
        unreadOnly: opts.unread,
      });

      // Save pagination state for --page next/prev
      savePageState('mail-inbox', {
        nextLink: result.nextLink,
        currentSkip: skip,
        top,
        resultCount: result.messages.length,
      });

      saveResultIds(result.messages, accountAlias, 'mail');

      // Redact PII from subjects and previews if requested
      if (options.redact) {
        const redactor = createRedactor();
        for (const msg of result.messages) {
          if (msg.subject) msg.subject = redactor.redact(msg.subject).redacted;
          if (msg.bodyPreview) msg.bodyPreview = redactor.redact(msg.bodyPreview).redacted;
        }
      }

      // Show pagination info if there are more pages
      if (result.nextLink) {
        await output(result.messages, 'mailList', globalOpts);
        const page = Math.floor(skip / top) + 1;
        console.error(`\nPage ${page} — use --page next for more results`);
      } else {
        await output(result.messages, 'mailList', globalOpts);
        if (skip > 0) {
          const page = Math.floor(skip / top) + 1;
          console.error(`\nPage ${page} (last page) — use --page prev to go back`);
        }
      }
    });

  mail
    .command('read [messageId]')
    .description('Read a message')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--plain', 'request plain text body')
    .option('--body-preview', 'show only the body preview (~255 chars) instead of full body')
    .option('--truncate <chars>', 'truncate body to specified number of characters')
    .option('--latest-reply', 'extract only the latest reply, stripping quoted thread content')
    .option('--attachments', 'include attachment list in output')
    .option('--redact', 'redact PII (emails, phones, SSNs, etc.) from output')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        plain: options.plain, bodyPreview: options.bodyPreview, truncate: options.truncate,
        latestReply: options.latestReply, attachments: options.attachments,
      });
      const resolved = resolveId(messageId || opts.messageId);
      const id = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { client } = await buildClient(globalOpts);
      const message = await mailApi.getMessage(client, id, { preferPlainText: opts.plain });

      // Apply body transformations for large email handling
      if (opts.bodyPreview && message.bodyPreview) {
        message.body = { contentType: 'Text', content: message.bodyPreview };
      } else if (opts.latestReply && message.body?.content) {
        // Strip quoted reply chain — keeps only the most recent reply. In JSON mode, preserve the
        // full body and add latestReply field so the agent can access either version. In text
        // mode, replace body in-place.
        const { latestReply, wasStripped } = extractLatestReply(
          message.body.content, message.body.contentType
        );
        if (resolveFormat(globalOpts) === 'json') {
          message.latestReply = latestReply;
          message._replyWasStripped = wasStripped;
        } else {
          message.body.content = wasStripped
            ? latestReply + '\n\n... [quoted reply chain stripped — use without --latest-reply for full thread]'
            : latestReply;
        }
      } else if (opts.truncate && message.body?.content) {
        const maxChars = parseInt(opts.truncate);
        if (message.body.content.length > maxChars) {
          message.body.content = message.body.content.slice(0, maxChars) + '\n\n... [truncated at ' + maxChars + ' chars, full body is ' + message.body.content.length + ' chars]';
        }
      }

      // Fetch attachment metadata if requested or if message has attachments in JSON mode
      if (opts.attachments || (message.hasAttachments && globalOpts.format === 'json')) {
        try {
          message.attachmentList = await mailApi.listAttachments(client, id);
        } catch (err) {
          console.error(`Warning: Could not fetch attachments: ${err.message}`);
          message.attachmentList = [];
        }
      }

      // Redact PII if requested
      if (opts.redact || options.redact) {
        const redactor = createRedactor();
        if (message.body?.content) {
          const { redacted } = redactor.redact(message.body.content);
          message.body.content = redacted;
        }
        if (message.bodyPreview) {
          const { redacted } = redactor.redact(message.bodyPreview);
          message.bodyPreview = redacted;
        }
        if (message.subject) {
          const { redacted } = redactor.redact(message.subject);
          message.subject = redacted;
        }

        // Include mapping in JSON output for agent round-trips
        if (globalOpts.format === 'json') {
          message._redactionMapping = redactor.getMapping();
        }
      }

      await output(message, 'mailDetail', globalOpts);
    });

  mail
    .command('search [query]')
    .description('Search messages')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--top <n>', 'number of results')
    .option('--skip <n>', 'skip first N results (for pagination)')
    .option('--page <direction>', 'page navigation: next or prev')
    .option('--redact', 'redact PII from results')
    .action(async (query, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { top: options.top, skip: options.skip, page: options.page });
      const q = query || opts.query;

      if (!q && !opts.page) {
        console.error('Error: query is required (positional arg or "query" in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      const top = parseInt(opts.top || '25');
      let skip = parseInt(opts.skip || '0');

      if (opts.page) {
        const saved = getPageState('mail-search');
        if (opts.page === 'next') {
          if (!saved || !saved.nextLink) {
            console.error('No more pages. You are at the last page of results.');
            process.exit(1);
          }
          skip = saved.currentSkip + saved.top;
        } else if (opts.page === 'prev') {
          if (!saved || saved.currentSkip <= 0) {
            console.error('Already at the first page.');
            process.exit(1);
          }
          skip = Math.max(0, saved.currentSkip - saved.top);
        } else {
          console.error(`Invalid --page value: "${opts.page}". Use "next" or "prev".`);
          process.exit(1);
        }
      }

      const result = await mailApi.searchMessages(client, q || '', {
        top,
        skip,
      });

      savePageState('mail-search', {
        nextLink: result.nextLink,
        currentSkip: skip,
        top,
        resultCount: result.messages.length,
      });

      saveResultIds(result.messages, accountAlias, 'mail');

      // Redact PII from results if requested
      if (options.redact) {
        const redactor = createRedactor();
        for (const msg of result.messages) {
          if (msg.subject) msg.subject = redactor.redact(msg.subject).redacted;
          if (msg.bodyPreview) msg.bodyPreview = redactor.redact(msg.bodyPreview).redacted;
        }
      }

      await output(result.messages, 'mailList', globalOpts);

      if (result.nextLink) {
        const page = Math.floor(skip / top) + 1;
        console.error(`\nPage ${page} — use --page next for more results`);
      } else if (skip > 0) {
        const page = Math.floor(skip / top) + 1;
        console.error(`\nPage ${page} (last page) — use --page prev to go back`);
      }
    });

  mail
    .command('folders')
    .description('List mail folders')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .action(async (options) => {
      const globalOpts = program.opts();
      const { client } = await buildClient(globalOpts);
      const folders = await mailApi.listFolders(client);

      await output(folders, 'folderList', globalOpts);
    });

  mail
    .command('drafts')
    .description('List draft emails')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--top <n>', 'number of drafts')
    .option('--skip <n>', 'skip first N drafts')
    .option('--redact', 'redact PII from subject and preview')
    .action(async (options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        top: options.top, skip: options.skip,
      });

      const { client, accountAlias } = await buildClient(globalOpts);
      const top = parseInt(opts.top || '25');
      const skip = parseInt(opts.skip || '0');

      // List messages from the Drafts folder — same API as inbox but different folder. This dedicated command is more discoverable than `mail inbox --folder Drafts`.
      const result = await mailApi.listMessages(client, {
        folder: 'Drafts', top, skip,
      });

      saveResultIds(result.messages, accountAlias, 'mail');

      if (options.redact) {
        const redactor = createRedactor();
        for (const msg of result.messages) {
          if (msg.subject) msg.subject = redactor.redact(msg.subject).redacted;
          if (msg.bodyPreview) msg.bodyPreview = redactor.redact(msg.bodyPreview).redacted;
        }
      }

      await output(result.messages, 'mailList', globalOpts);
    });

  // ── Attachment commands ─────────────────────────────────

  mail
    .command('attachments <messageId>')
    .description('List attachments on a message')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const resolved = resolveId(messageId);
      const id = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }
      const { client } = await buildClient(globalOpts);
      const attachments = await mailApi.listAttachments(client, id);
      await output(attachments, 'attachmentList', globalOpts);
    });

  mail
    .command('download-attachment <messageId> <attachmentId>')
    .description('Download an attachment to a file')
    .option('--output-dir <dir>', 'directory to save attachment (default: current directory)', '.')
    .action(async (messageId, attachmentId, options) => {
      const globalOpts = program.opts();
      const resolved = resolveId(messageId);
      const msgId = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }
      const { client } = await buildClient(globalOpts);

      const attachment = await mailApi.getAttachment(client, msgId, attachmentId);
      if (!attachment || !attachment.contentBytes) {
        console.error('Error: Attachment has no downloadable content.');
        process.exitCode = 1;
        return;
      }

      const { writeFileSync, mkdirSync } = await import('fs');
      const { join } = await import('path');

      mkdirSync(options.outputDir, { recursive: true });
      const fileName = attachment.name || `attachment-${attachmentId}`;
      const filePath = join(options.outputDir, fileName);
      writeFileSync(filePath, Buffer.from(attachment.contentBytes, 'base64'));
      console.log(`Downloaded: ${filePath} (${formatFileSize(attachment.size || 0)})`);
    });

  // ── Write commands ─────────────────────────────────────

  mail
    .command('draft')
    .description('Create a draft email')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--to <address>', 'recipient email(s), comma-separated')
    .option('--subject <subject>', 'email subject')
    .option('--body <body>', 'email body text')
    .option('--body-file <path>', 'read body from file (text or HTML)')
    .option('--body-content-type <type>', 'body content type: Text or HTML (auto-detected from .html/.htm file extension)')
    .option('--cc <addresses>', 'CC recipients (comma-separated)')
    .option('--bcc <addresses>', 'BCC recipients (comma-separated)')
    .option('--importance <level>', 'importance: low, normal, high', 'normal')
    .option('--template-vars <vars>', 'template variables as key=value pairs (comma-separated)')
    .option('--attach <file...>', 'attach file(s) to the draft')
    .option('--send', 'send the draft immediately after creating it')
    .option('--yes', 'skip confirmation')
    .action(async (options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        to: options.to, subject: options.subject, body: options.body,
        bodyFile: options.bodyFile, bodyContentType: options.bodyContentType,
        cc: options.cc, bcc: options.bcc, importance: options.importance,
        attach: options.attach, send: options.send, yes: options.yes,
        templateVars: options.templateVars,
      });

      // Parse --template-vars "name=Jeff,date=Today" into { name: "Jeff", date: "Today" }. This
      // runs AFTER mergeInput so CLI key=value pairs overlay any templateVars object from JSON
      // input, matching the "CLI flags always win" convention.
      if (options.templateVars && typeof options.templateVars === 'string') {
        const vars = {};
        for (const pair of options.templateVars.split(',')) {
          const eqIdx = pair.indexOf('=');
          if (eqIdx > 0) {
            vars[pair.substring(0, eqIdx).trim()] = pair.substring(eqIdx + 1).trim();
          }
        }
        opts.templateVars = { ...(opts.templateVars || {}), ...vars };
      }

      if (!opts.to) {
        console.error('Error: --to is required (or "to" in --input JSON)');
        process.exit(1);
      }
      if (!opts.subject) {
        console.error('Error: --subject is required (or "subject" in --input JSON)');
        process.exit(1);
      }

      const { client, accountEmail, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, opts.send ? 'compose and send' : 'create draft');

      const bodyResult = await resolveBody(opts);

      const draft = {
        subject: opts.subject,
        body: bodyResult,
        toRecipients: parseRecipients(opts.to, accountEmail),
        importance: opts.importance || 'normal',
      };

      if (opts.cc) draft.ccRecipients = parseRecipients(opts.cc, accountEmail);
      if (opts.bcc) draft.bccRecipients = parseRecipients(opts.bcc, accountEmail);

      const toDisplay = Array.isArray(opts.to) ? opts.to.join(', ') : opts.to;

      if (needsConfirmation(globalOpts, opts)) {
        console.log(opts.send ? '\n📤 COMPOSE & SEND' : '\n📧 CREATE DRAFT');
        console.log('─'.repeat(40));
        console.log(`To:      ${toDisplay}`);
        if (opts.cc) console.log(`Cc:      ${Array.isArray(opts.cc) ? opts.cc.join(', ') : opts.cc}`);
        if (opts.bcc) console.log(`Bcc:     ${Array.isArray(opts.bcc) ? opts.bcc.join(', ') : opts.bcc}`);
        console.log(`Subject: ${opts.subject}`);
        console.log(`Type:    ${bodyResult.contentType}`);
        console.log(`Body:    ${bodyResult.content.substring(0, 200)}${bodyResult.content.length > 200 ? '...' : ''}`);
        console.log('─'.repeat(40));
        if (opts.send) {
          console.log('⚠️  This will compose and SEND the message immediately. It cannot be undone.');
        } else {
          console.log('This creates a DRAFT. It will NOT be sent.');
        }
        const ok = await confirm(opts.send ? '\nCompose and send?' : '\nCreate this draft?');
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await mailApi.createDraft(client, draft);

      // Attach files to the draft if --attach was specified
      if (opts.attach && opts.attach.length > 0) {
        const { readFileSync } = await import('fs');
        const { basename, extname } = await import('path');
        const draftId = result.id;

        for (const filePath of opts.attach) {
          try {
            const fileData = readFileSync(filePath);
            const fileName = basename(filePath);
            const ext = extname(filePath).toLowerCase();

            // Common MIME type mapping for frequently-attached file types
            const mimeTypes = {
              '.pdf': 'application/pdf', '.doc': 'application/msword',
              '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
              '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
              '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
              '.gif': 'image/gif', '.txt': 'text/plain', '.csv': 'text/csv',
              '.zip': 'application/zip', '.html': 'text/html',
            };
            const contentType = mimeTypes[ext] || 'application/octet-stream';
            const contentBytes = fileData.toString('base64');

            if (fileData.length > 3 * 1024 * 1024) {
              console.error(`Warning: ${fileName} is ${formatFileSize(fileData.length)}, exceeds 3MB inline limit. Use upload session for large files.`);
              continue;
            }

            await mailApi.addAttachment(client, draftId, { name: fileName, contentType, contentBytes });
            console.log(`  Attached: ${fileName} (${formatFileSize(fileData.length)})`);
          } catch (err) {
            console.error(`Error attaching ${filePath}: ${err.message}`);
          }
        }
      }

      // Send immediately if --send was specified
      if (opts.send) {
        const draftId = result.id;
        await mailApi.sendDraft(client, draftId);
        result.sent = true;
      }

      // Save the draft to last-results so `mail send 1` works immediately
      saveResultIds([result], accountAlias, 'mail');

      // Friendly output for interactive use (skip in JSON mode — callers parse the full object)
      if (!globalOpts.json) {
        const to = opts.to || '(none)';
        console.log(`\n✅ Draft created: 1`);
        console.log(`   To:      ${to}`);
        console.log(`   Subject: ${result.subject || '(no subject)'}`);
        if (result.sent) {
          console.log(`   Status:  ✉️  Sent!`);
        } else {
          console.log(`   Send it: outlook-cli mail send 1`);
        }
        console.log('');
        return;
      }

      await output(result, 'generic', globalOpts);
    });

  mail
    .command('reply [messageId]')
    .description('Create a reply draft')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--body <body>', 'reply body text')
    .option('--body-file <path>', 'read body from file (text or HTML)')
    .option('--body-content-type <type>', 'body content type: Text or HTML (auto-detected from .html/.htm file extension)')
    .option('--template-vars <vars>', 'template variables as key=value pairs (comma-separated)')
    .option('--all', 'reply to all recipients')    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        body: options.body, bodyFile: options.bodyFile,
        bodyContentType: options.bodyContentType,
        replyAll: options.all, yes: options.yes,
        templateVars: options.templateVars,
      });

      // Parse --template-vars "name=Jeff,date=Today" into { name: "Jeff", date: "Today" }. Runs
      // AFTER mergeInput so CLI key=value pairs overlay JSON input templateVars.
      if (options.templateVars && typeof options.templateVars === 'string') {
        const vars = {};
        for (const pair of options.templateVars.split(',')) {
          const eqIdx = pair.indexOf('=');
          if (eqIdx > 0) {
            vars[pair.substring(0, eqIdx).trim()] = pair.substring(eqIdx + 1).trim();
          }
        }
        opts.templateVars = { ...(opts.templateVars || {}), ...vars };
      }

      const resolved = resolveId(messageId || opts.messageId);
      const id = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, 'create reply draft');

      const replyAll = opts.replyAll || opts.all || false;
      const bodyResult = await resolveBody(opts);

      if (needsConfirmation(globalOpts, opts)) {
        const original = await mailApi.getMessage(client, id, {});
        console.log(`\n📧 CREATE ${replyAll ? 'REPLY-ALL' : 'REPLY'} DRAFT`);
        console.log('─'.repeat(40));
        console.log(`Original from: ${original.from?.emailAddress?.address}`);
        console.log(`Original subj: ${original.subject}`);
        if (bodyResult.content) console.log(`Body:    ${bodyResult.content.substring(0, 200)}${bodyResult.content.length > 200 ? '...' : ''}`);
        console.log('─'.repeat(40));
        const ok = await confirm('\nCreate this reply draft?');
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await mailApi.createReplyDraft(client, id, {
        body: bodyResult.content || opts.body,
        bodyContentType: bodyResult.contentType,
        replyAll,
      });

      await output(result, 'generic', globalOpts);
    });

  mail
    .command('forward [messageId]')
    .description('Create a forward draft')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--to <address>', 'forward to address(es), comma-separated')
    .option('--comment <text>', 'add a comment')
    .option('--body-file <path>', 'read comment from file')
    .option('--body-content-type <type>', 'comment content type: Text or HTML (auto-detected from .html/.htm file extension)')
    .option('--template-vars <vars>', 'template variables as key=value pairs (comma-separated)')
    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        to: options.to, comment: options.comment,
        bodyFile: options.bodyFile, bodyContentType: options.bodyContentType,
        yes: options.yes, templateVars: options.templateVars,
      });

      // Parse --template-vars "name=Jeff,date=Today" into { name: "Jeff", date: "Today" }. Runs
      // AFTER mergeInput so CLI key=value pairs overlay JSON input templateVars.
      if (options.templateVars && typeof options.templateVars === 'string') {
        const vars = {};
        for (const pair of options.templateVars.split(',')) {
          const eqIdx = pair.indexOf('=');
          if (eqIdx > 0) {
            vars[pair.substring(0, eqIdx).trim()] = pair.substring(eqIdx + 1).trim();
          }
        }
        opts.templateVars = { ...(opts.templateVars || {}), ...vars };
      }

      const resolved = resolveId(messageId || opts.messageId);
      const id = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }
      if (!opts.to) {
        console.error('Error: --to is required (or "to" in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, 'create forward draft');

      let comment = opts.comment || '';
      if (opts.bodyFile) {
        const bodyResult = await resolveBody(opts);
        comment = bodyResult.content;
      }

      if (needsConfirmation(globalOpts, opts)) {
        const original = await mailApi.getMessage(client, id, {});
        const toDisplay = Array.isArray(opts.to) ? opts.to.join(', ') : opts.to;
        console.log('\n📧 CREATE FORWARD DRAFT');
        console.log('─'.repeat(40));
        console.log(`Forward to: ${toDisplay}`);
        console.log(`Original:   ${original.subject}`);
        if (comment) console.log(`Comment:    ${comment.substring(0, 200)}${comment.length > 200 ? '...' : ''}`);
        console.log('─'.repeat(40));
        const ok = await confirm('\nCreate this forward draft?');
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await mailApi.createForwardDraft(client, id, {
        to: Array.isArray(opts.to) ? opts.to.join(',') : opts.to,
        comment,
      });

      await output(result, 'generic', globalOpts);
    });

  mail
    .command('move [messageId]')
    .description('Move a message to a folder')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--folder <name>', 'destination folder name or ID')
    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { folder: options.folder, yes: options.yes });
      const resolved = resolveId(messageId || opts.messageId);
      const id = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }
      if (!opts.folder) {
        console.error('Error: --folder is required (or "folder" in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, 'move message');

      if (needsConfirmation(globalOpts, opts)) {
        const ok = await confirm(`Move message to "${opts.folder}"?`);
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await mailApi.moveMessage(client, id, opts.folder);
      await output({ success: true, messageId: id, movedTo: opts.folder, newId: result?.id }, 'generic', globalOpts);
    });

  mail
    .command('flag [messageId]')
    .description('Flag or unflag a message')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--unflag', 'remove flag')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { unflag: options.unflag });
      const resolved = resolveId(messageId || opts.messageId);
      const id = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, 'flag message');

      const flagged = !opts.unflag;
      await mailApi.flagMessage(client, id, flagged);

      await output({ success: true, messageId: id, flagged }, 'generic', globalOpts);
    });

  mail
    .command('mark-read [messageId]')
    .description('Mark a message as read or unread')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--unread', 'mark as unread instead')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { unread: options.unread });
      const resolved = resolveId(messageId || opts.messageId);
      const id = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, 'mark message read/unread');

      const isRead = !opts.unread;
      await mailApi.markRead(client, id, isRead);

      await output({ success: true, messageId: id, isRead }, 'generic', globalOpts);
    });

  // ── Send command ────────────────────────────────────
  // Sends an existing draft. This is irreversible — confirmation is always shown unless --yes is
  // passed.

  mail
    .command('send [messageId]')
    .description('Send an existing draft')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { yes: options.yes });
      const resolved = resolveId(messageId || opts.messageId);
      const id = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, 'send draft');

      if (needsConfirmation(globalOpts, opts)) {
        const msg = await mailApi.getMessage(client, id, {});
        const to = msg.toRecipients?.map(r => r.emailAddress?.address).join(', ') || '(none)';
        console.log('\n📤 SEND DRAFT');
        console.log('─'.repeat(40));
        if (globalOpts.as) console.log(`On behalf of: ${globalOpts.as}`);
        console.log(`To:           ${to}`);
        console.log(`Subject:      ${msg.subject}`);
        console.log('─'.repeat(40));
        console.log('⚠️  This will SEND the message. It cannot be undone.');
        const ok = await confirm('\nSend this draft?');
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      await mailApi.sendDraft(client, id);
      await output({ success: true, messageId: id, sent: true }, 'generic', globalOpts);
    });

  // ── Delete command ─────────────────────────────────────

  mail
    .command('delete [messageId]')
    .description('Delete a message (soft-delete to Deleted Items)')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { yes: options.yes });
      const resolved = resolveId(messageId || opts.messageId);
      const id = resolved.id;

      // If resolveId returned an account (short ID lookup) and user didn't explicitly pass --account, use the stored account so the command targets the right mailbox automatically.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, 'delete message');

      if (needsConfirmation(globalOpts, opts)) {
        const ok = await confirm('Delete this message? (moves to Deleted Items)');
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      await mailApi.deleteMessage(client, id);
      await output({ success: true, messageId: id, deleted: true }, 'generic', globalOpts);
    });

  // ── Watch alias ─────────────────────────────────────────
  // Delegates to the top-level watch command so users can type either `outlook-cli watch` or
  // `outlook-cli mail watch`.

  mail
    .command('watch')
    .description('Watch for mail changes in real-time (alias for top-level watch)')
    .option('--interval <seconds>', 'poll interval in seconds (min: 30, default: 60)', '60')
    .option('--no-mail', 'don\'t watch mail changes')
    .option('--no-calendar', 'don\'t watch calendar changes')
    .option('--folder <name>', 'mail folder to watch (default: Inbox)', 'Inbox')
    .option('--jsonl', 'output events as JSON Lines')
    .option('--heartbeat', 'emit periodic heartbeat events')
    .option('--heartbeat-interval <seconds>', 'heartbeat interval (default: 300)', '300')
    .option('--config <path>', 'path to watch config JSON file')
    .option('--validate', 'validate the config file and exit')
    .action(async (options) => {
      // Re-dispatch to the top-level watch command handler
      const watchCmd = program.commands.find(c => c.name() === 'watch');
      if (watchCmd) {
        await watchCmd._actionHandler(options);
      } else {
        console.error('Error: watch command not found. Use `outlook-cli watch` instead.');
        process.exitCode = 1;
      }
    });

  program.addCommand(mail);
}
