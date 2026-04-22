/**
 * Schedule parser for watch config.
 *
 * Parses schedule strings into schedulers that compute next-run delays.
 * Three formats are supported:
 *
 *   Duration: "30s", "5m", "1h", "2h30m"   → fixed interval polling
 *   Cron:     "cron: *​/5 * * * *"           → cron-based scheduling
 *   Time:     "at: 6:00,12:00,18:00"        → specific daily times
 *
 * Minimum interval for duration-based schedules is 30 seconds (30000ms)
 * to respect Microsoft Graph API rate limits.
 */

const MIN_INTERVAL_MS = 30000;

/**
 * Parse a schedule string into a scheduler object.
 *
 * @param {string} scheduleStr - Schedule string in one of the supported formats
 * @returns {{ type: 'interval'|'cron'|'time', nextRunIn: () => number }}
 *   Scheduler with a nextRunIn() method that returns milliseconds until next run
 * @throws {Error} If the schedule string is invalid or below minimum interval
 */
export function parseSchedule(scheduleStr) {
  if (typeof scheduleStr !== 'string' || !scheduleStr.trim()) {
    throw new Error('Schedule string is required');
  }

  const str = scheduleStr.trim();

  if (str.startsWith('cron:')) {
    return parseCronSchedule(str.slice(5).trim());
  }

  if (str.startsWith('at:')) {
    return parseTimeSchedule(str.slice(3).trim());
  }

  return parseDurationSchedule(str);
}

/**
 * Parse a duration string like "30s", "5m", "1h", "2h30m" into a fixed-interval scheduler.
 *
 * @param {string} str - Duration string
 * @returns {{ type: 'interval', intervalMs: number, nextRunIn: () => number }}
 */
function parseDurationSchedule(str) {
  const ms = parseDurationToMs(str);

  if (ms < MIN_INTERVAL_MS) {
    throw new Error(`Minimum interval is 30 seconds, got ${str}`);
  }

  return {
    type: 'interval',
    intervalMs: ms,
    nextRunIn() {
      return ms;
    },
  };
}

/**
 * Parse a duration string to milliseconds.
 *
 * Supports: "30s", "5m", "1h", "2h30m", "90s"
 *
 * @param {string} str - Duration string
 * @returns {number} Duration in milliseconds
 */
export function parseDurationToMs(str) {
  const pattern = /^(?:(\d+)h)?(?:(\d+)m)?(?:(\d+)s)?$/;
  const match = str.match(pattern);

  if (!match || (!match[1] && !match[2] && !match[3])) {
    throw new Error(`Invalid duration format: "${str}". Expected formats: 30s, 5m, 1h, 2h30m`);
  }

  const hours = parseInt(match[1] || '0', 10);
  const minutes = parseInt(match[2] || '0', 10);
  const seconds = parseInt(match[3] || '0', 10);

  return (hours * 3600 + minutes * 60 + seconds) * 1000;
}

/**
 * Parse a cron expression into a cron-based scheduler.
 *
 * Supports basic cron with 5 fields: minute hour day-of-month month day-of-week
 * Field values: *, number, star-slash-N (step), N-M (range)
 *
 * @param {string} cronExpr - Cron expression (5 fields)
 * @returns {{ type: 'cron', nextRunIn: () => number }}
 */
function parseCronSchedule(cronExpr) {
  const fields = cronExpr.split(/\s+/);
  if (fields.length !== 5) {
    throw new Error(`Invalid cron expression: "${cronExpr}". Expected 5 fields (minute hour dom month dow)`);
  }

  const parsed = {
    minutes: parseCronField(fields[0], 0, 59),
    hours: parseCronField(fields[1], 0, 23),
    daysOfMonth: parseCronField(fields[2], 1, 31),
    months: parseCronField(fields[3], 1, 12),
    daysOfWeek: parseCronField(fields[4], 0, 6),
  };

  return {
    type: 'cron',
    nextRunIn() {
      return computeNextCronRun(parsed);
    },
  };
}

/**
 * Parse a single cron field into an array of valid values.
 *
 * @param {string} field - Cron field value (*, N, N-M, *​/N)
 * @param {number} min - Minimum value for this field
 * @param {number} max - Maximum value for this field
 * @returns {number[]} Array of valid values
 */
export function parseCronField(field, min, max) {
  // Wildcard: all values
  if (field === '*') {
    return allValues(min, max);
  }

  // Step: */N
  if (field.startsWith('*/')) {
    const step = parseInt(field.slice(2), 10);
    if (isNaN(step) || step <= 0) {
      throw new Error(`Invalid cron step: "${field}"`);
    }
    const values = [];
    for (let i = min; i <= max; i += step) {
      values.push(i);
    }
    return values;
  }

  // Range: N-M
  if (field.includes('-')) {
    const [startStr, endStr] = field.split('-');
    const start = parseInt(startStr, 10);
    const end = parseInt(endStr, 10);
    if (isNaN(start) || isNaN(end) || start < min || end > max || start > end) {
      throw new Error(`Invalid cron range: "${field}"`);
    }
    return allValues(start, end);
  }

  // Exact value
  const val = parseInt(field, 10);
  if (isNaN(val) || val < min || val > max) {
    throw new Error(`Invalid cron value: "${field}" (expected ${min}-${max})`);
  }
  return [val];
}

/**
 * Generate an array of all integers from min to max inclusive.
 */
function allValues(min, max) {
  const result = [];
  for (let i = min; i <= max; i++) result.push(i);
  return result;
}

/**
 * Compute milliseconds until the next cron match.
 *
 * Brute-force approach: walk forward minute by minute from now until
 * we find a match. Capped at 48 hours to avoid infinite loops.
 *
 * @param {object} parsed - Parsed cron fields
 * @returns {number} Milliseconds until next run
 */
function computeNextCronRun(parsed) {
  const now = new Date();

  // Start from the next minute boundary
  const candidate = new Date(now);
  candidate.setSeconds(0, 0);
  candidate.setMinutes(candidate.getMinutes() + 1);

  const maxIterations = 48 * 60; // 48 hours of minutes

  for (let i = 0; i < maxIterations; i++) {
    if (
      parsed.minutes.includes(candidate.getMinutes()) &&
      parsed.hours.includes(candidate.getHours()) &&
      parsed.daysOfMonth.includes(candidate.getDate()) &&
      parsed.months.includes(candidate.getMonth() + 1) &&
      parsed.daysOfWeek.includes(candidate.getDay())
    ) {
      return candidate.getTime() - now.getTime();
    }
    candidate.setMinutes(candidate.getMinutes() + 1);
  }

  // Fallback: run in 1 hour if no match found in 48h window
  return 3600000;
}

/**
 * Parse a time-of-day schedule like "6:00,12:00,18:00".
 *
 * @param {string} timeStr - Comma-separated HH:MM times
 * @returns {{ type: 'time', nextRunIn: () => number }}
 */
function parseTimeSchedule(timeStr) {
  const times = timeStr.split(',').map(t => {
    const trimmed = t.trim();
    const match = trimmed.match(/^(\d{1,2}):(\d{2})$/);
    if (!match) {
      throw new Error(`Invalid time format: "${trimmed}". Expected HH:MM`);
    }
    const hours = parseInt(match[1], 10);
    const minutes = parseInt(match[2], 10);
    if (hours > 23 || minutes > 59) {
      throw new Error(`Invalid time: "${trimmed}"`);
    }
    return { hours, minutes };
  });

  if (times.length === 0) {
    throw new Error('At least one time is required for "at:" schedule');
  }

  return {
    type: 'time',
    nextRunIn() {
      return computeNextTimeRun(times);
    },
  };
}

/**
 * Compute milliseconds until the next time-of-day match.
 *
 * @param {{ hours: number, minutes: number }[]} times - Target times
 * @returns {number} Milliseconds until next run
 */
function computeNextTimeRun(times) {
  const now = new Date();
  let minDelay = Infinity;

  for (const { hours, minutes } of times) {
    const target = new Date(now);
    target.setHours(hours, minutes, 0, 0);

    // If this time already passed today, schedule for tomorrow
    if (target.getTime() <= now.getTime()) {
      target.setDate(target.getDate() + 1);
    }

    const delay = target.getTime() - now.getTime();
    if (delay < minDelay) {
      minDelay = delay;
    }
  }

  return minDelay;
}
