import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as calendarApi from '../graph/calendar.js';
import { formatEventList, formatEventDetail, formatCalendarList, formatOutput } from '../output/formatter.js';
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

export function registerCalendarCommands(program) {
  const calendar = new Command('calendar').description('Calendar operations');

  calendar
    .command('today')
    .description("Show today's events")
    .option('--timezone <tz>', 'timezone (e.g. America/Los_Angeles)', Intl.DateTimeFormat().resolvedOptions().timeZone)
    .action(async (options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const events = await calendarApi.getTodayEvents(client, { timezone: options.timezone });

      if (globalOpts.json) {
        formatOutput(events, { json: true });
      } else {
        formatEventList(events, 'Today');
      }
    });

  calendar
    .command('week')
    .description("Show this week's events")
    .option('--timezone <tz>', 'timezone', Intl.DateTimeFormat().resolvedOptions().timeZone)
    .action(async (options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const events = await calendarApi.getWeekEvents(client, { timezone: options.timezone });

      if (globalOpts.json) {
        formatOutput(events, { json: true });
      } else {
        formatEventList(events, 'This Week');
      }
    });

  calendar
    .command('range')
    .description('Show events in a date range')
    .requiredOption('--start <date>', 'start date (ISO 8601)')
    .requiredOption('--end <date>', 'end date (ISO 8601)')
    .option('--timezone <tz>', 'timezone', Intl.DateTimeFormat().resolvedOptions().timeZone)
    .action(async (options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const events = await calendarApi.getEventsInRange(client, {
        start: options.start,
        end: options.end,
        timezone: options.timezone,
      });

      if (globalOpts.json) {
        formatOutput(events, { json: true });
      } else {
        formatEventList(events, `${options.start} to ${options.end}`);
      }
    });

  calendar
    .command('view <eventId>')
    .description('View event details')
    .action(async (eventId) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const event = await calendarApi.getEvent(client, eventId);

      if (globalOpts.json) {
        formatOutput(event, { json: true });
      } else {
        formatEventDetail(event);
      }
    });

  calendar
    .command('list-calendars')
    .description('List all calendars')
    .action(async () => {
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
    .requiredOption('--subject <subject>', 'event subject')
    .requiredOption('--start <datetime>', 'start date/time (ISO 8601)')
    .requiredOption('--end <datetime>', 'end date/time (ISO 8601)')
    .option('--timezone <tz>', 'timezone', Intl.DateTimeFormat().resolvedOptions().timeZone)
    .option('--body <body>', 'event body/description')
    .option('--location <location>', 'event location')
    .option('--attendees <emails>', 'attendee emails (comma-separated)')
    .option('--yes', 'skip confirmation')
    .action(async (options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const event = {
        subject: options.subject,
        start: { dateTime: options.start, timeZone: options.timezone },
        end: { dateTime: options.end, timeZone: options.timezone },
      };

      if (options.body) {
        event.body = { contentType: 'Text', content: options.body };
      }
      if (options.location) {
        event.location = { displayName: options.location };
      }
      if (options.attendees) {
        event.attendees = options.attendees.split(',').map(email => ({
          emailAddress: { address: email.trim() },
          type: 'required',
        }));
      }

      if (!options.yes && !globalOpts.json) {
        console.log('\n📅 CREATE EVENT');
        console.log('─'.repeat(40));
        console.log(`Subject:  ${options.subject}`);
        console.log(`Start:    ${options.start}`);
        console.log(`End:      ${options.end}`);
        console.log(`Timezone: ${options.timezone}`);
        if (options.location) console.log(`Location: ${options.location}`);
        if (options.attendees) console.log(`Attendees: ${options.attendees}`);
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
