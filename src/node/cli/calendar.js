/**
 * Calendar CLI commands — today, week, range, view, list-calendars, create.
 *
 * DELEGATE ACCESS: Like mail.js, the --as flag enables delegate calendar access.
 * The buildClient helper resolves aliases and sets up the Graph client with the
 * correct userPath ("/me" or "/users/{email}").
 *
 * ATTENDEE ALIAS RESOLUTION: The parseAttendees helper resolves each attendee through the alias
 * system (see contacts/aliases.js). This means users can write `--attendees fred,jane` and each
 * name is resolved to an email via aliases. All attendees default to "required" type —
 * "optional" attendees can be set via JSON input.
 */

import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as calendarApi from '../graph/calendar.js';
import { output, resolveFormat } from '../output/render.js';
import { loadInput, mergeInput, resolveBody } from '../input.js';
import { resolveAlias } from '../contacts/aliases.js';
import { createInterface } from 'readline';
import { assertWriteAllowed } from '../security/write-guard.js';
import { saveResultIds, resolveId } from '../output/last-results.js';

function confirm(question) {
  const rl = createInterface({ input: process.stdin, output: process.stdout });
  return new Promise((resolve) => {
    rl.question(`${question} (y/N) `, (answer) => {
      rl.close();
      resolve(answer.toLowerCase() === 'y' || answer.toLowerCase() === 'yes');
    });
  });
}

function needsConfirmation(globalOpts, opts) {
  if (opts.yes) return false;
  if (globalOpts.output) return false;
  return resolveFormat(globalOpts) === 'text';
}

/**
 * Parse attendees from CLI string or JSON array into Graph API format.
 *
 * Each attendee token is resolved through the alias system — if a token
 * contains "@" it's treated as an email; otherwise it's looked up as an alias.
 * All attendees are set to "required" type by default.
 *
 * @param {string|Array} value - Comma-separated string or array of email/alias tokens
 * @returns {Array<{emailAddress:{address:string}, type:string}>|undefined}
 */
function parseAttendees(value) {
  if (!value) return undefined;
  if (Array.isArray(value)) {
    return value.map(email => {
      const resolved = resolveAlias(email.trim());
      return { emailAddress: { address: resolved }, type: 'required' };
    });
  }
  return value.split(',').map(email => {
    const resolved = resolveAlias(email.trim());
    return { emailAddress: { address: resolved }, type: 'required' };
  });
}

/**
 * Build a Graph API client for the current account, with optional delegate access.
 * Same pattern as mail.js buildClient — shared logic could be extracted in future.
 */
async function buildClient(globalOpts) {
  const delegateFor = globalOpts.as ? resolveAlias(globalOpts.as) : undefined;
  const { account, alias } = await resolveAccount(globalOpts.account);
  const client = await createGraphClient(alias, account, { delegateFor });
  return { client, accountAlias: alias };
}

export function registerCalendarCommands(program) {
  const calendar = new Command('calendar').description('Calendar operations');

  calendar
    .command('today')
    .description("Show today's events")
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--timezone <tz>', 'timezone (e.g. America/Los_Angeles)', Intl.DateTimeFormat().resolvedOptions().timeZone)
    .action(async (options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { timezone: options.timezone });

      const { client, accountAlias } = await buildClient(globalOpts);
      const events = await calendarApi.getTodayEvents(client, { timezone: opts.timezone });

      saveResultIds(events, accountAlias, 'calendar');
      await output(events, 'eventList', globalOpts, 'Today');
    });

  calendar
    .command('week')
    .description("Show this week's events")
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--timezone <tz>', 'timezone', Intl.DateTimeFormat().resolvedOptions().timeZone)
    .action(async (options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { timezone: options.timezone });

      const { client, accountAlias } = await buildClient(globalOpts);
      const events = await calendarApi.getWeekEvents(client, { timezone: opts.timezone });

      saveResultIds(events, accountAlias, 'calendar');
      await output(events, 'eventList', globalOpts, 'This Week');
    });

  calendar
    .command('range')
    .description('Show events in a date range')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--start <date>', 'start date (ISO 8601)')
    .option('--end <date>', 'end date (ISO 8601)')
    .option('--timezone <tz>', 'timezone', Intl.DateTimeFormat().resolvedOptions().timeZone)
    .action(async (options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        start: options.start, end: options.end, timezone: options.timezone,
      });

      if (!opts.start || !opts.end) {
        console.error('Error: --start and --end are required (or provide in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      const events = await calendarApi.getEventsInRange(client, {
        start: opts.start, end: opts.end, timezone: opts.timezone,
      });

      saveResultIds(events, accountAlias, 'calendar');
      await output(events, 'eventList', globalOpts, `${opts.start} to ${opts.end}`);
    });

  calendar
    .command('view [eventId]')
    .description('View event details')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .action(async (eventId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const rawId = eventId || jsonInput.eventId;

      if (!rawId) {
        console.error('Error: eventId is required (positional arg or "eventId" in --input JSON)');
        process.exit(1);
      }

      const resolved = resolveId(rawId);
      const id = resolved.id;

      // Use the stored account from last-results when the user passed a short index and didn't explicitly specify --account.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      const { client } = await buildClient(globalOpts);
      const event = await calendarApi.getEvent(client, id);

      await output(event, 'eventDetail', globalOpts);
    });

  calendar
    .command('list-calendars')
    .description('List all calendars')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .action(async (options) => {
      const globalOpts = program.opts();
      const { client } = await buildClient(globalOpts);
      const calendars = await calendarApi.listCalendars(client);

      await output(calendars, 'calendarList', globalOpts);
    });

  calendar
    .command('create')
    .description('Create a calendar event')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--subject <subject>', 'event subject')
    .option('--start <datetime>', 'start date/time (ISO 8601)')
    .option('--end <datetime>', 'end date/time (ISO 8601)')
    .option('--timezone <tz>', 'timezone', Intl.DateTimeFormat().resolvedOptions().timeZone)
    .option('--body <body>', 'event body/description')
    .option('--body-file <path>', 'read body from file (text or HTML)')
    .option('--body-content-type <type>', 'body content type: Text or HTML', 'Text')
    .option('--location <location>', 'event location')
    .option('--attendees <emails>', 'attendee emails (comma-separated)')
    .option('--yes', 'skip confirmation')
    .action(async (options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, {
        subject: options.subject, start: options.start, end: options.end,
        timezone: options.timezone, body: options.body, bodyFile: options.bodyFile,
        bodyContentType: options.bodyContentType, location: options.location,
        attendees: options.attendees, yes: options.yes,
      });

      if (!opts.subject) {
        console.error('Error: --subject is required (or "subject" in --input JSON)');
        process.exit(1);
      }
      if (!opts.start || !opts.end) {
        console.error('Error: --start and --end are required (or provide in --input JSON)');
        process.exit(1);
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, 'create event');

      const tz = opts.timezone || Intl.DateTimeFormat().resolvedOptions().timeZone;
      const event = {
        subject: opts.subject,
        start: { dateTime: opts.start, timeZone: tz },
        end: { dateTime: opts.end, timeZone: tz },
      };

      if (opts.body || opts.bodyFile) {
        const bodyResult = await resolveBody(opts);
        event.body = bodyResult;
      }
      if (opts.location) {
        event.location = { displayName: opts.location };
      }
      const attendees = parseAttendees(opts.attendees);
      if (attendees) {
        event.attendees = attendees;
      }

      if (needsConfirmation(globalOpts, opts)) {
        const attendeeDisplay = Array.isArray(opts.attendees) ? opts.attendees.join(', ') : opts.attendees;
        console.log('\n📅 CREATE EVENT');
        console.log('─'.repeat(40));
        console.log(`Subject:  ${opts.subject}`);
        console.log(`Start:    ${opts.start}`);
        console.log(`End:      ${opts.end}`);
        console.log(`Timezone: ${tz}`);
        if (opts.location) console.log(`Location: ${opts.location}`);
        if (attendeeDisplay) console.log(`Attendees: ${attendeeDisplay}`);
        console.log('─'.repeat(40));
        const ok = await confirm('\nCreate this event?');
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await calendarApi.createEvent(client, event);
      await output(result, 'generic', globalOpts);
    });

  calendar
    .command('delete [eventId]')
    .description('Delete a calendar event')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--yes', 'skip confirmation')
    .action(async (eventId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const rawId = eventId || jsonInput.eventId;

      if (!rawId) {
        console.error('Error: eventId is required (positional arg or "eventId" in --input JSON)');
        process.exit(1);
      }

      const resolved = resolveId(rawId);
      const id = resolved.id;

      // Use the stored account from last-results when the user passed a short index and didn't explicitly specify --account.
      if (resolved.accountAlias && !globalOpts.account) {
        globalOpts.account = resolved.accountAlias;
      }

      const { client, accountAlias } = await buildClient(globalOpts);
      assertWriteAllowed(accountAlias, 'delete event');

      if (needsConfirmation(globalOpts, options)) {
        const ok = await confirm(`Delete event ${id}?`);
        if (!ok) {
          console.log('Cancelled.');
          return;
        }
      }

      const result = await calendarApi.deleteEvent(client, id);
      await output(result, 'generic', globalOpts);
    });

  program.addCommand(calendar);
}
