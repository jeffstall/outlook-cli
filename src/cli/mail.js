import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as mailApi from '../graph/mail.js';
import { formatMailList, formatMailDetail, formatFolderList, formatOutput } from '../output/formatter.js';
import { loadInput, mergeInput, resolveBody } from '../input.js';
import { createInterface } from 'readline';

function confirm(question) {
  const rl = createInterface({ input: process.stdin, output: process.stdout });
  return new Promise((resolve) => {
    rl.question(`${question} (y/N) `, (answer) => {
      rl.close();
      resolve(answer.toLowerCase() === 'y' || answer.toLowerCase() === 'yes');
    });
  });
}

function parseRecipients(value) {
  if (!value) return [];
  if (Array.isArray(value)) return value.map(a => ({ emailAddress: { address: a.trim() } }));
  return value.split(',').map(a => ({ emailAddress: { address: a.trim() } }));
}

export function registerMailCommands(program) {
  const mail = new Command('mail').description('Email operations');

  // ── Read commands ──────────────────────────────────────

  mail
    .command('inbox')
    .description('List inbox messages')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--top <n>', 'number of messages')
    .option('--unread', 'show unread only')
    .option('--folder <name>', 'folder name (default: Inbox)')
    .action(async (options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        top: options.top, unread: options.unread, folder: options.folder,
      });

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const messages = await mailApi.listMessages(client, {
        folder: opts.folder || 'Inbox',
        top: parseInt(opts.top || '25'),
        unreadOnly: opts.unread,
      });

      if (globalOpts.json) {
        formatOutput(messages, { json: true });
      } else {
        formatMailList(messages);
      }
    });

  mail
    .command('read [messageId]')
    .description('Read a message')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--plain', 'request plain text body')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { plain: options.plain });
      const id = messageId || opts.messageId;

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);
      const message = await mailApi.getMessage(client, id, { preferPlainText: opts.plain });

      if (globalOpts.json) {
        formatOutput(message, { json: true });
      } else {
        formatMailDetail(message);
      }
    });

  mail
    .command('search [query]')
    .description('Search messages')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--top <n>', 'number of results')
    .action(async (query, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { top: options.top });
      const q = query || opts.query;

      if (!q) {
        console.error('Error: query is required (positional arg or "query" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);
      const messages = await mailApi.searchMessages(client, q, { top: parseInt(opts.top || '25') });

      if (globalOpts.json) {
        formatOutput(messages, { json: true });
      } else {
        formatMailList(messages);
      }
    });

  mail
    .command('folders')
    .description('List mail folders')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .action(async (options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);
      const folders = await mailApi.listFolders(client);

      if (globalOpts.json) {
        formatOutput(folders, { json: true });
      } else {
        formatFolderList(folders);
      }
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
    .option('--body-content-type <type>', 'body content type: Text or HTML', 'Text')
    .option('--cc <addresses>', 'CC recipients (comma-separated)')
    .option('--bcc <addresses>', 'BCC recipients (comma-separated)')
    .option('--importance <level>', 'importance: low, normal, high', 'normal')
    .option('--yes', 'skip confirmation')
    .action(async (options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        to: options.to, subject: options.subject, body: options.body,
        bodyFile: options.bodyFile, bodyContentType: options.bodyContentType,
        cc: options.cc, bcc: options.bcc, importance: options.importance,
        yes: options.yes,
      });

      if (!opts.to) {
        console.error('Error: --to is required (or "to" in --input JSON)');
        process.exit(1);
      }
      if (!opts.subject) {
        console.error('Error: --subject is required (or "subject" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const bodyResult = await resolveBody(opts);

      const draft = {
        subject: opts.subject,
        body: bodyResult,
        toRecipients: parseRecipients(opts.to),
        importance: opts.importance || 'normal',
      };

      if (opts.cc) draft.ccRecipients = parseRecipients(opts.cc);
      if (opts.bcc) draft.bccRecipients = parseRecipients(opts.bcc);

      const toDisplay = Array.isArray(opts.to) ? opts.to.join(', ') : opts.to;

      if (!opts.yes && !globalOpts.json) {
        console.log('\n📧 CREATE DRAFT');
        console.log('─'.repeat(40));
        console.log(`To:      ${toDisplay}`);
        if (opts.cc) console.log(`Cc:      ${Array.isArray(opts.cc) ? opts.cc.join(', ') : opts.cc}`);
        if (opts.bcc) console.log(`Bcc:     ${Array.isArray(opts.bcc) ? opts.bcc.join(', ') : opts.bcc}`);
        console.log(`Subject: ${opts.subject}`);
        console.log(`Type:    ${bodyResult.contentType}`);
        console.log(`Body:    ${bodyResult.content.substring(0, 200)}${bodyResult.content.length > 200 ? '...' : ''}`);
        console.log('─'.repeat(40));
        console.log('This creates a DRAFT. It will NOT be sent.');
        const ok = await confirm('\nCreate this draft?');
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await mailApi.createDraft(client, draft);

      if (globalOpts.json) {
        formatOutput(result, { json: true });
      } else {
        console.log(`✓ Draft created (ID: ${result.id})`);
      }
    });

  mail
    .command('reply [messageId]')
    .description('Create a reply draft')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--body <body>', 'reply body text')
    .option('--body-file <path>', 'read body from file (text or HTML)')
    .option('--body-content-type <type>', 'body content type: Text or HTML', 'Text')
    .option('--all', 'reply to all recipients')
    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        body: options.body, bodyFile: options.bodyFile,
        bodyContentType: options.bodyContentType,
        replyAll: options.all, yes: options.yes,
      });
      const id = messageId || opts.messageId;

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const replyAll = opts.replyAll || opts.all || false;
      const bodyResult = await resolveBody(opts);

      if (!opts.yes && !globalOpts.json) {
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

      if (globalOpts.json) {
        formatOutput(result, { json: true });
      } else {
        console.log(`✓ Reply draft created (ID: ${result.id})`);
      }
    });

  mail
    .command('forward [messageId]')
    .description('Create a forward draft')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--to <address>', 'forward to address(es), comma-separated')
    .option('--comment <text>', 'add a comment')
    .option('--body-file <path>', 'read comment from file')
    .option('--body-content-type <type>', 'comment content type: Text or HTML', 'Text')
    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        to: options.to, comment: options.comment,
        bodyFile: options.bodyFile, bodyContentType: options.bodyContentType,
        yes: options.yes,
      });
      const id = messageId || opts.messageId;

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }
      if (!opts.to) {
        console.error('Error: --to is required (or "to" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      // Resolve comment from file if provided
      let comment = opts.comment || '';
      if (opts.bodyFile) {
        const bodyResult = await resolveBody(opts);
        comment = bodyResult.content;
      }

      if (!opts.yes && !globalOpts.json) {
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

      if (globalOpts.json) {
        formatOutput(result, { json: true });
      } else {
        console.log(`✓ Forward draft created (ID: ${result.id})`);
      }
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
      const id = messageId || opts.messageId;

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }
      if (!opts.folder) {
        console.error('Error: --folder is required (or "folder" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      if (!opts.yes && !globalOpts.json) {
        const ok = await confirm(`Move message to "${opts.folder}"?`);
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await mailApi.moveMessage(client, id, opts.folder);

      if (globalOpts.json) {
        formatOutput(result, { json: true });
      } else {
        console.log(`✓ Message moved to "${opts.folder}".`);
      }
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
      const id = messageId || opts.messageId;

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const flagged = !opts.unflag;
      await mailApi.flagMessage(client, id, flagged);

      if (globalOpts.json) {
        formatOutput({ success: true, messageId: id, flagged }, { json: true });
      } else {
        console.log(`✓ Message ${flagged ? 'flagged' : 'unflagged'}.`);
      }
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
      const id = messageId || opts.messageId;

      if (!id) {
        console.error('Error: messageId is required (positional arg or "messageId" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const isRead = !opts.unread;
      await mailApi.markRead(client, id, isRead);

      if (globalOpts.json) {
        formatOutput({ success: true, messageId: id, isRead }, { json: true });
      } else {
        console.log(`✓ Message marked as ${isRead ? 'read' : 'unread'}.`);
      }
    });

  program.addCommand(mail);
}
