import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as calendarApi from '../graph/calendar.js';
import { formatEventList, formatEventDetail, formatCalendarList, formatOutput } from '../output/formatter.js';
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

function parseAttendees(value) {
  if (!value) return undefined;
  if (Array.isArray(value)) {
    return value.map(email => ({ emailAddress: { address: email.trim() }, type: 'required' }));
  }
  return value.split(',').map(email => ({ emailAddress: { address: email.trim() }, type: 'required' }));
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

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);
      const events = await calendarApi.getTodayEvents(client, { timezone: opts.timezone });

      if (globalOpts.json) {
        formatOutput(events, { json: true });
      } else {
        formatEventList(events, 'Today');
      }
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

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);
      const events = await calendarApi.getWeekEvents(client, { timezone: opts.timezone });

      if (globalOpts.json) {
        formatOutput(events, { json: true });
      } else {
        formatEventList(events, 'This Week');
      }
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

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);
      const events = await calendarApi.getEventsInRange(client, {
        start: opts.start, end: opts.end, timezone: opts.timezone,
      });

      if (globalOpts.json) {
        formatOutput(events, { json: true });
      } else {
        formatEventList(events, `${opts.start} to ${opts.end}`);
      }
    });

  calendar
    .command('view [eventId]')
    .description('View event details')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .action(async (eventId, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const id = eventId || jsonInput.eventId;

      if (!id) {
        console.error('Error: eventId is required (positional arg or "eventId" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);
      const event = await calendarApi.getEvent(client, id);

      if (globalOpts.json) {
        formatOutput(event, { json: true });
      } else {
        formatEventDetail(event);
      }
    });

  calendar
    .command('list-calendars')
    .description('List all calendars')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .action(async (options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);
      const calendars = await calendarApi.listCalendars(client);

      if (globalOpts.json) {
        formatOutput(calendars, { json: true });
      } else {
        formatCalendarList(calendars);
      }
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

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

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

      if (!opts.yes && !globalOpts.json) {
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

      if (globalOpts.json) {
        formatOutput(result, { json: true });
      } else {
        console.log(`✓ Event created (ID: ${result.id})`);
      }
    });

  program.addCommand(calendar);
}
