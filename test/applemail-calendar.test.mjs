import assert from 'node:assert/strict';
import test from 'node:test';
import { appleExtra } from '../src/applemail-extra.mjs';

function event(id, start, extra = {}) {
  return {
    id, event_identifier: 'series-id', calendar_id: 'calendar-id', calendar_title: 'Work',
    source_id: 'source-id', source_title: 'Exchange', title: id,
    start_at: `2026-09-11T${start}:00:00.000Z`, end_at: `2026-09-11T${start}:30:00.000Z`,
    all_day: false, time_zone: 'Asia/Shanghai', recurring: true,
    has_recurrence_rules: true, is_detached: false, canceled: false, status: 'confirmed',
    occurrence_at: `2026-09-11T${start}:00:00.000Z`, location: null, url: null, ...extra
  };
}

test('Apple calendar status uses the independent EventKit workflow without authorization', async () => {
  const calls = [];
  const result = await appleExtra('applemail_calendar_status', {}, {
    platform: 'darwin',
    calendarQueryNative: request => { calls.push(request); return { authorization: 'full_access' }; }
  });
  assert.deepEqual(result, {
    backend: 'eventkit', readOnly: true, authorization: 'fullAccess', available: true, platform: 'darwin'
  });
  assert.deepEqual(calls, [{ action: 'status' }]);
});

test('Apple calendar agenda preserves camelCase, occurrence IDs, canceled filtering, and pagination', async () => {
  const calls = [];
  const rows = [event('occurrence-b', '09'), event('occurrence-a', '08'),
    event('canceled', '10', { canceled: true, status: 'canceled' })];
  const service = {
    platform: 'darwin',
    calendarQueryNative: request => { calls.push(request); return { items: rows }; }
  };
  const first = await appleExtra('applemail_agenda', {
    date: '2026-09-11', calendarIds: ['calendar-id', 'calendar-id'], query: ' Work ',
    includeDetails: true, includeCanceled: false, limit: 1, performance: true
  }, service);
  assert.equal(first.items[0].id, 'occurrence-a');
  assert.equal(first.items[0].eventIdentifier, 'series-id');
  assert.equal(first.items[0].occurrenceDate, '2026-09-11T08:00:00.000Z');
  assert.equal(first.totalMatched, 2);
  assert.equal(first.excludedCanceled, 1);
  assert.equal(first.complete, false);
  assert.ok(first.nextCursor);
  assert.equal(first.range.timeZone, 'Asia/Shanghai');
  assert.equal(first.performance.helperCalls, 1);
  assert.deepEqual(calls[0], {
    action: 'agenda', from_date: '2026-09-11', end_date_exclusive: '2026-09-12',
    time_zone: 'Asia/Shanghai', calendar_ids: ['calendar-id'], query: ' Work ',
    include_details: true, include_canceled: true, compatibility: true
  });

  const second = await appleExtra('applemail_agenda', {
    date: '2026-09-11', calendarIds: ['calendar-id'], query: ' Work ',
    includeDetails: true, includeCanceled: false, limit: 1, cursor: first.nextCursor
  }, service);
  assert.deepEqual(second.items.map(item => item.id), ['occurrence-b']);
  assert.equal(second.nextCursor, null);
  assert.equal(calls.length, 2);
});

test('Apple calendar agenda sends a missing query as native null', async () => {
  let request;
  const result = await appleExtra('applemail_agenda', { days: 7, limit: 1 }, {
    platform: 'darwin',
    calendarQueryNative: value => { request = value; return { items: [event('today', '08')] }; }
  });
  assert.equal(result.totalMatched, 1);
  assert.equal(request.query, null);
});

test('Apple calendar list returns the legacy source fields and rejects implicit arguments', async () => {
  const calls = [];
  const result = await appleExtra('applemail_calendars', {}, {
    platform: 'darwin',
    calendarQueryNative: request => {
      calls.push(request);
      return { items: [
        { id: 'b', title: 'Office', source_id: 's', source_title: 'Exchange', source_type: 'EKSourceType.exchange', allows_content_modifications: false },
        { id: 'a', title: 'Home', source_id: 's2', source_title: 'iCloud', source_type: 'EKSourceType.caldav', allows_content_modifications: true }
      ] };
    }
  });
  assert.deepEqual(result.map(item => item.id), ['a', 'b']);
  assert.equal(result[0].sourceType, 'caldav');
  assert.deepEqual(calls, [{ action: 'calendars', compatibility: true }]);
  await assert.rejects(appleExtra('applemail_calendars', { limit: 1 }, {
    platform: 'darwin', calendarQueryNative: () => assert.fail('invalid arguments reached EventKit')
  }), { code: 'CALENDAR_INVALID_REQUEST' });
});
