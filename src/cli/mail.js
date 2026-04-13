import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as mailApi from '../graph/mail.js';
import { formatMailList, formatMailDetail, formatFolderList, formatOutput } from '../output/formatter.js';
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

export function registerMailCommands(program) {
  const mail = new Command('mail').description('Email operations');

  mail
    .command('inbox')
    .description('List inbox messages')
    .option('--top <n>', 'number of messages', '25')
    .option('--unread', 'show unread only')
    .option('--folder <name>', 'folder name (default: Inbox)')
    .action(async (options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const messages = await mailApi.listMessages(client, {
        folder: options.folder || 'Inbox',
        top: parseInt(options.top),
        unreadOnly: options.unread,
      });

      if (globalOpts.json) {
        formatOutput(messages, { json: true });
      } else {
        formatMailList(messages);
      }
    });

  mail
    .command('read <messageId>')
    .description('Read a message')
    .option('--plain', 'request plain text body')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const message = await mailApi.getMessage(client, messageId, { preferPlainText: options.plain });

      if (globalOpts.json) {
        formatOutput(message, { json: true });
      } else {
        formatMailDetail(message);
      }
    });

  mail
    .command('search <query>')
    .description('Search messages')
    .option('--top <n>', 'number of results', '25')
    .action(async (query, options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const messages = await mailApi.searchMessages(client, query, { top: parseInt(options.top) });

      if (globalOpts.json) {
        formatOutput(messages, { json: true });
      } else {
        formatMailList(messages);
      }
    });

  mail
    .command('folders')
    .description('List mail folders')
    .action(async () => {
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

  mail
    .command('draft')
    .description('Create a draft email')
    .requiredOption('--to <address>', 'recipient email address')
    .requiredOption('--subject <subject>', 'email subject')
    .option('--body <body>', 'email body text')
    .option('--body-file <path>', 'read body from file')
    .option('--cc <addresses>', 'CC recipients (comma-separated)')
    .option('--importance <level>', 'importance: low, normal, high', 'normal')
    .option('--yes', 'skip confirmation')
    .action(async (options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      let body = options.body || '';
      if (options.bodyFile) {
        const { readFile } = await import('fs/promises');
        body = await readFile(options.bodyFile, 'utf-8');
      }

      const draft = {
        subject: options.subject,
        body: { contentType: 'Text', content: body },
        toRecipients: options.to.split(',').map(addr => ({ emailAddress: { address: addr.trim() } })),
        importance: options.importance,
      };

      if (options.cc) {
        draft.ccRecipients = options.cc.split(',').map(addr => ({ emailAddress: { address: addr.trim() } }));
      }

      if (!options.yes && !globalOpts.json) {
        console.log('\n📧 CREATE DRAFT');
        console.log('─'.repeat(40));
        console.log(`To:      ${options.to}`);
        if (options.cc) console.log(`Cc:      ${options.cc}`);
        console.log(`Subject: ${options.subject}`);
        console.log(`Body:    ${body.substring(0, 200)}${body.length > 200 ? '...' : ''}`);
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
    .command('reply <messageId>')
    .description('Create a reply draft')
    .option('--body <body>', 'reply body text')
    .option('--all', 'reply to all recipients')
    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const replyAll = options.all || false;

      if (!options.yes && !globalOpts.json) {
        const original = await mailApi.getMessage(client, messageId, {});
        console.log(`\n📧 CREATE ${replyAll ? 'REPLY-ALL' : 'REPLY'} DRAFT`);
        console.log('─'.repeat(40));
        console.log(`Original from: ${original.from?.emailAddress?.address}`);
        console.log(`Original subj: ${original.subject}`);
        console.log('─'.repeat(40));
        const ok = await confirm('\nCreate this reply draft?');
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await mailApi.createReplyDraft(client, messageId, {
        body: options.body,
        replyAll,
      });

      if (globalOpts.json) {
        formatOutput(result, { json: true });
      } else {
        console.log(`✓ Reply draft created (ID: ${result.id})`);
      }
    });

  mail
    .command('forward <messageId>')
    .description('Create a forward draft')
    .requiredOption('--to <address>', 'forward to address')
    .option('--comment <text>', 'add a comment')
    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      if (!options.yes && !globalOpts.json) {
        const original = await mailApi.getMessage(client, messageId, {});
        console.log('\n📧 CREATE FORWARD DRAFT');
        console.log('─'.repeat(40));
        console.log(`Forward to: ${options.to}`);
        console.log(`Original:   ${original.subject}`);
        if (options.comment) console.log(`Comment:    ${options.comment}`);
        console.log('─'.repeat(40));
        const ok = await confirm('\nCreate this forward draft?');
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await mailApi.createForwardDraft(client, messageId, {
        to: options.to,
        comment: options.comment,
      });

      if (globalOpts.json) {
        formatOutput(result, { json: true });
      } else {
        console.log(`✓ Forward draft created (ID: ${result.id})`);
      }
    });

  mail
    .command('move <messageId>')
    .description('Move a message to a folder')
    .requiredOption('--folder <name>', 'destination folder name or ID')
    .option('--yes', 'skip confirmation')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      if (!options.yes && !globalOpts.json) {
        const ok = await confirm(`Move message to "${options.folder}"?`);
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await mailApi.moveMessage(client, messageId, options.folder);

      if (globalOpts.json) {
        formatOutput(result, { json: true });
      } else {
        console.log(`✓ Message moved to "${options.folder}".`);
      }
    });

  mail
    .command('flag <messageId>')
    .description('Flag or unflag a message')
    .option('--unflag', 'remove flag')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const flagged = !options.unflag;
      await mailApi.flagMessage(client, messageId, flagged);

      if (globalOpts.json) {
        formatOutput({ success: true, messageId, flagged }, { json: true });
      } else {
        console.log(`✓ Message ${flagged ? 'flagged' : 'unflagged'}.`);
      }
    });

  mail
    .command('mark-read <messageId>')
    .description('Mark a message as read or unread')
    .option('--unread', 'mark as unread instead')
    .action(async (messageId, options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const isRead = !options.unread;
      await mailApi.markRead(client, messageId, isRead);

      if (globalOpts.json) {
        formatOutput({ success: true, messageId, isRead }, { json: true });
      } else {
        console.log(`✓ Message marked as ${isRead ? 'read' : 'unread'}.`);
      }
    });

  program.addCommand(mail);
}
