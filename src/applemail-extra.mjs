// Apple Mail-compatible calendar tools backed directly by this project's
// signed EventKit helper. The old Apple Mail MCP socket is intentionally not
// consulted: calendar TCC authorization belongs to this helper bundle.

import { appleIndex } from './applemail-index.mjs';
import { runtimeDir } from './runtime.mjs';
import { runCalendarWorkflow } from './calendar-workflow.mjs';

const calendarTools = new Set(['applemail_calendar_status', 'applemail_calendars', 'applemail_agenda']);
const agendaKeys = new Set([
  'date', 'fromDate', 'toDate', 'days', 'calendarIds', 'query', 'includeDetails',
  'includeCanceled', 'limit', 'cursor', 'performance'
]);

const authorizationNames = {
  not_determined: 'notDetermined',
  denied: 'denied',
  restricted: 'restricted',
  full_access: 'fullAccess',
  write_only: 'writeOnly',
  unknown: 'restricted'
};

const errorNames = {
  INVALID_ARGUMENT: 'CALENDAR_INVALID_REQUEST',
  CALENDAR_AUTH_REQUIRED: 'CALENDAR_PERMISSION_REQUIRED',
  CALENDAR_TIMEOUT: 'CALENDAR_HELPER_TIMEOUT',
  CALENDAR_QUERY_TOO_LARGE: 'CALENDAR_OUTPUT_LIMIT',
  CALENDAR_UNAVAILABLE: 'CALENDAR_HELPER_UNAVAILABLE'
};

function calendarError(code, message) {
  return Object.assign(new Error(message), { code });
}

function object(value) {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value));
}

function checkObject(value) {
  if (!object(value)) throw calendarError('CALENDAR_INVALID_REQUEST', 'Calendar arguments must be an object.');
}

function checkKeys(value, allowed) {
  checkObject(value);
  for (const key of Object.keys(value)) {
    if (!allowed.has(key)) throw calendarError('CALENDAR_INVALID_REQUEST', `Unknown calendar option: ${key}.`);
  }
}

function validateAgendaInput(args) {
  checkKeys(args, agendaKeys);
  for (const key of ['includeDetails', 'includeCanceled', 'performance']) {
    if (args[key] !== undefined && typeof args[key] !== 'boolean') {
      throw calendarError('CALENDAR_INVALID_REQUEST', `${key} must be a boolean.`);
    }
  }
  if (args.query !== undefined && (typeof args.query !== 'string' || args.query.length > 4096)) {
    throw calendarError('CALENDAR_INVALID_REQUEST', 'query must be a string of at most 4096 characters.');
  }
  if (args.cursor !== undefined && (typeof args.cursor !== 'string' || !args.cursor.length || args.cursor.length > 4096)) {
    throw calendarError('CALENDAR_INVALID_REQUEST', 'cursor must be a nonempty pagination token.');
  }
  if (args.limit !== undefined && (!Number.isInteger(args.limit) || args.limit < 1 || args.limit > 100)) {
    throw calendarError('CALENDAR_INVALID_REQUEST', 'limit must be an integer from 1 to 100.');
  }
  if (args.days !== undefined && (!Number.isInteger(args.days) || args.days < 1 || args.days > 366)) {
    throw calendarError('CALENDAR_INVALID_REQUEST', 'days must be an integer from 1 to 366.');
  }
  if (args.calendarIds !== undefined) {
    if (!Array.isArray(args.calendarIds) || args.calendarIds.length > 100
      || args.calendarIds.some(id => typeof id !== 'string' || !id || id.length > 4096)) {
      throw calendarError('CALENDAR_INVALID_REQUEST', 'calendarIds must contain at most 100 nonempty calendar IDs, each at most 4096 characters.');
    }
  }
  return {
    ...(args.date === undefined ? {} : { date: args.date }),
    ...(args.fromDate === undefined ? {} : { from_date: args.fromDate }),
    ...(args.toDate === undefined ? {} : { to_date: args.toDate }),
    ...(args.days === undefined ? {} : { days: args.days }),
    ...(args.calendarIds === undefined ? {} : { calendar_ids: [...new Set(args.calendarIds)].sort() }),
    ...(args.query === undefined ? {} : { query: args.query }),
    ...(args.includeDetails === undefined ? {} : { include_details: args.includeDetails }),
    ...(args.includeCanceled === undefined ? {} : { include_canceled: args.includeCanceled }),
    ...(args.limit === undefined ? {} : { limit: args.limit }),
    ...(args.cursor === undefined ? {} : { cursor: args.cursor }),
    // The Apple Mail contract has always used Beijing civil dates and does
    // not expose a time_zone argument.
    time_zone: 'Asia/Shanghai'
  };
}

function legacyStatus(result, platform) {
  const authorization = authorizationNames[result?.authorization] ?? 'restricted';
  return {
    backend: 'eventkit',
    readOnly: true,
    authorization,
    available: authorization === 'fullAccess',
    platform
  };
}

function unavailableStatus(error, platform) {
  return {
    backend: 'eventkit',
    readOnly: true,
    authorization: 'unknown',
    available: false,
    platform,
    error: { code: error.code, message: error.message }
  };
}

function legacyCalendar(row) {
  return {
    id: row.id,
    name: row.title ?? null,
    sourceId: row.source_id ?? null,
    source: row.source_title ?? null,
    sourceType: row.source_type?.replace(/^EKSourceType\./, '') ?? 'unknown',
    readOnly: true,
    allowsContentModifications: row.allows_content_modifications ?? false
  };
}

function legacyParticipant(row) {
  if (!row || typeof row !== 'object') return row ?? null;
  return {
    name: row.name ?? null,
    url: row.url ?? null,
    role: row.role ?? null,
    status: row.status ?? null,
    type: row.type ?? null,
    isCurrentUser: row.is_current_user ?? false,
    truncated: row.truncated ?? false
  };
}

function legacyEvent(row) {
  const event = {
    id: row.id,
    eventIdentifier: row.event_identifier ?? null,
    calendarId: row.calendar_id,
    calendarName: row.calendar_title ?? null,
    source: row.source_title ?? null,
    sourceId: row.source_id ?? null,
    title: row.title ?? null,
    start: row.start_at,
    end: row.end_at,
    allDay: Boolean(row.all_day),
    timeZone: row.time_zone ?? null,
    status: row.status ?? (row.canceled ? 'canceled' : 'none'),
    location: row.location ?? null,
    url: row.url ?? null,
    hasRecurrenceRules: Boolean(row.has_recurrence_rules ?? row.recurring),
    isDetached: Boolean(row.is_detached),
    occurrenceDate: row.occurrence_at ?? null
  };
  if (event.allDay) {
    event.startDate = row.start_date ?? null;
    event.endDate = row.end_date_exclusive ?? null;
    event.endDateExclusive = true;
  }
  if (Object.hasOwn(row, 'notes') || Object.hasOwn(row, 'attendees') || Object.hasOwn(row, 'organizer')) {
    event.notes = row.notes ?? null;
    event.notesTruncated = Boolean(row.notes_truncated);
    event.attendees = Array.isArray(row.attendees) ? row.attendees.map(legacyParticipant) : [];
    event.attendeesTotal = row.attendees_total ?? event.attendees.length;
    event.attendeesTruncated = Boolean(row.attendees_truncated);
    event.organizer = row.organizer && typeof row.organizer === 'object'
      ? legacyParticipant(row.organizer) : null;
    event.organizerTruncated = Boolean(row.organizer_truncated);
  }
  return event;
}

function civilDayBefore(value) {
  const time = Date.parse(`${value}T00:00:00.000Z`);
  return new Date(time - 86400000).toISOString().slice(0, 10);
}

function shanghaiMidnight(value) {
  return new Date(`${value}T00:00:00+08:00`).toISOString();
}

function legacyRange(result) {
  const fromDate = result.from_date;
  const toDate = civilDayBefore(result.end_date_exclusive);
  return {
    fromDate,
    toDate,
    start: shanghaiMidnight(fromDate),
    end: shanghaiMidnight(result.end_date_exclusive),
    timeZone: 'Asia/Shanghai'
  };
}

function mapError(error) {
  const code = errorNames[error?.code] ?? error?.code ?? 'CALENDAR_NATIVE_ERROR';
  return Object.assign(new Error(error?.message ?? String(error)), { code });
}

function workflowOptions(service) {
  const stateDir = service.calendarStateDir ?? `${service.stateDir ?? runtimeDir}-calendar`;
  const options = { stateDir, legacy: true };
  if (typeof service.calendarQueryNative === 'function') options.queryNative = service.calendarQueryNative;
  if (service.calendarNow !== undefined) options.now = typeof service.calendarNow === 'function'
    ? service.calendarNow() : service.calendarNow;
  return options;
}

async function runLegacyCalendar(action, args, service, started) {
  const platform = service.platform ?? process.platform;
  const run = service.runCalendarWorkflow ?? runCalendarWorkflow;
  const options = workflowOptions(service);
  try {
    if (action === 'status') {
      const result = await run('status', {}, options);
      return legacyStatus(result, platform);
    }
    if (action === 'calendars') {
      checkKeys(args, new Set());
      let cursor;
      const items = [];
      do {
        const page = await run('calendars', { limit: 4096, ...(cursor ? { cursor } : {}) }, options);
        items.push(...(page.items ?? []).map(legacyCalendar));
        cursor = page.next_cursor;
      } while (cursor);
      return items.sort((left, right) => String(left.id).localeCompare(String(right.id)));
    }
    const page = await run('agenda', validateAgendaInput(args), options);
    const items = page.items.map(legacyEvent);
    const result = {
      timeZone: 'Asia/Shanghai',
      readOnly: true,
      source: 'macOS EventKit',
      items,
      count: items.length,
      totalMatched: page.total_count,
      excludedCanceled: page.excluded_canceled ?? 0,
      complete: page.complete,
      nextCursor: page.next_cursor,
      range: legacyRange(page)
    };
    if (args.performance === true) {
      result.performance = { durationMs: Number((performance.now() - started).toFixed(3)), helperCalls: 1 };
    }
    return result;
  } catch (error) {
    if (action === 'status' && error?.code === 'CALENDAR_UNAVAILABLE') return unavailableStatus(error, platform);
    throw mapError(error);
  }
}

export async function appleExtra(name, args = {}, service = {}) {
  if (!calendarTools.has(name)) return appleIndex(name, args, service);
  checkObject(args);
  if (name === 'applemail_calendar_status') checkKeys(args, new Set());
  // Status, calendars, and agenda never infer or request authorization.
  return runLegacyCalendar(name === 'applemail_calendar_status' ? 'status'
    : name === 'applemail_calendars' ? 'calendars' : 'agenda', args, service, performance.now());
}
