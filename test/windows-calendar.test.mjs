import assert from 'node:assert/strict';
import { execFile, execFileSync } from 'node:child_process';
import { EventEmitter } from 'node:events';
import { PassThrough, Writable } from 'node:stream';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import test from 'node:test';
import { OutlookBridge } from '../src/bridge.mjs';
import { runCalendarWorkflow, zonedDayStart } from '../src/calendar-workflow.mjs';
import { windowsPowerShell } from '../src/windows-powershell.mjs';

function fakeWorker(respond) {
  const state = { requests: [], ended: false };
  const spawnWorker = () => {
    const worker = new EventEmitter();
    worker.exitCode = null;
    worker.stdout = new PassThrough();
    worker.stderr = new PassThrough();
    worker.stdin = new Writable({
      write(chunk, encoding, callback) {
        const request = JSON.parse(chunk.toString());
        state.requests.push(request);
        const reply = respond(request);
        worker.stdout.write(JSON.stringify({ id: request.id, ...reply }) + '\n');
        callback();
      },
      final(callback) {
        state.ended = true;
        callback();
        worker.exitCode = 0;
        setImmediate(() => worker.emit('exit', 0));
      },
    });
    worker.kill = () => { worker.exitCode ??= 1; worker.emit('exit', 1); };
    return worker;
  };
  return { state, options: { platform: 'win32', createBridge: () => new OutlookBridge({ spawnWorker, enableWindowsFulltext: false }) } };
}

test('local midnight converts to UTC across offsets and daylight saving changes', () => {
  assert.equal(new Date(zonedDayStart('2026-12-03', 'Asia/Shanghai')).toISOString(), '2026-12-02T16:00:00.000Z');
  assert.equal(new Date(zonedDayStart('2026-03-08', 'America/New_York')).toISOString(), '2026-03-08T05:00:00.000Z');
  assert.equal(new Date(zonedDayStart('2026-03-09', 'America/New_York')).toISOString(), '2026-03-09T04:00:00.000Z');
  assert.equal(new Date(zonedDayStart('2026-11-01', 'America/New_York')).toISOString(), '2026-11-01T04:00:00.000Z');
  assert.equal(new Date(zonedDayStart('2026-12-03', 'UTC')).toISOString(), '2026-12-03T00:00:00.000Z');
});

test('Windows reads classic Outlook through the COM worker and ends the worker', async () => {
  const event = {
    id: 'evt_1', calendar_id: 'cal_1', title: 'Weekly sync', start_at: '2026-12-03T06:00:00.000Z',
    end_at: '2026-12-03T07:00:00.000Z', all_day: false, time_zone: 'China Standard Time', recurring: false, canceled: false,
  };
  const { state, options } = fakeWorker(request => request.method === 'calendar_status'
    ? { result: { authorization: 'full_access', warnings: [{ code: 'OUTLOOK_STARTED', message: 'started' }] } }
    : { result: { items: [event] } });

  assert.deepEqual(await runCalendarWorkflow('status', {}, options), {
    source: 'outlook_com', data_scope: 'outlook_session', authorization: 'full_access', can_read: true,
    warnings: [{ code: 'OUTLOOK_STARTED', message: 'started' }],
  });
  assert.equal(state.ended, true);

  const agenda = await runCalendarWorkflow('agenda', { date: '2026-12-03', time_zone: 'Asia/Shanghai', query: ' sync ' }, options);
  assert.equal(agenda.source, 'outlook_com');
  assert.deepEqual(agenda.items, [event]);
  assert.equal(agenda.complete, true);
  assert.deepEqual(state.requests.at(-1).params, {
    from_date: '2026-12-03', end_date_exclusive: '2026-12-04', time_zone: 'Asia/Shanghai', calendar_ids: [],
    query: 'sync', include_details: false, include_canceled: false,
    start_utc: '2026-12-02T16:00:00.000Z', end_utc: '2026-12-03T16:00:00.000Z',
  });

  await runCalendarWorkflow('calendars', {}, options);
  assert.equal(state.requests.at(-1).method, 'calendar_list');
});

test('Windows worker errors keep their codes', async () => {
  const { options } = fakeWorker(() => ({ error: { code: 'OUTLOOK_UNAVAILABLE', message: 'Open classic Outlook' } }));
  await assert.rejects(runCalendarWorkflow('agenda', { date: '2026-12-03' }, options), { code: 'OUTLOOK_UNAVAILABLE' });
  const missing = fakeWorker(() => ({ error: { code: 'CALENDAR_NOT_FOUND', message: 'missing' } }));
  await assert.rejects(runCalendarWorkflow('agenda', { calendar_ids: ['cal_x'] }, missing.options), { code: 'CALENDAR_NOT_FOUND' });
});

// Runs the worker's real calendar functions against fake Outlook objects.
function findPowerShell() {
  if (process.platform === 'win32') return windowsPowerShell;
  const candidate = process.env.OUTLOOK_TEST_PWSH || 'pwsh';
  try { execFileSync(candidate, ['-NoProfile', '-Command', '1'], { stdio: 'ignore' }); return candidate; } catch { return null; }
}
const shell = findPowerShell();
const harness = fileURLToPath(new URL('./fixtures/calendar-worker-harness.ps1', import.meta.url));
const worker = fileURLToPath(new URL('../powershell/worker.ps1', import.meta.url));
async function runWorker(method, params) {
  const { stdout } = await promisify(execFile)(shell, ['-NoLogo', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
    '-File', harness, '-Worker', worker, '-Request', JSON.stringify({ method, params })], { timeout: 60000 });
  const output = JSON.parse(stdout);
  if (output.error) throw Object.assign(new Error(output.error), { log: output.log });
  return output;
}

test('worker lists calendar folders and expands occurrences inside the exact range', { skip: !shell && 'PowerShell is not installed' }, async () => {
  const { result: list } = await runWorker('calendar_list', {});
  assert.deepEqual(list.items.map(item => item.title), ['Calendar', 'Team']);
  assert.ok(list.items.every(item => /^cal_[a-f0-9]{32}$/.test(item.id) && item.source_title === 'user@example.com'));

  const range = { start_utc: '2026-12-02T16:00:00.000Z', end_utc: '2026-12-03T16:00:00.000Z' };
  const { result, log } = await runWorker('calendar_agenda', { ...range, calendar_ids: [], query: null, include_details: true, include_canceled: false });
  assert.deepEqual(log.slice(0, 2), ['sort:[Start]', 'restrict:recurrences=True:sorted=[Start]']);
  const byTitle = Object.fromEntries(result.items.map(item => [item.title, item]));
  assert.deepEqual(Object.keys(byTitle).sort(), ['Holiday', 'Team offsite', 'Weekly sync']);
  assert.equal(byTitle['Weekly sync'].start_at, '2026-12-03T06:00:00.000Z');
  assert.equal(byTitle['Weekly sync'].occurrence_at, '2026-12-03T06:00:00.000Z');
  assert.equal(byTitle['Weekly sync'].location, 'Room 5');
  assert.deepEqual(byTitle['Weekly sync'].attendees, [{ name: 'Ana', url: 'mailto:ana@example.com' }, { name: 'Bo', url: '' }]);
  assert.equal(byTitle.Holiday.all_day, true);

  const canceled = await runWorker('calendar_agenda', { ...range, include_canceled: true });
  assert.ok(canceled.result.items.some(item => item.title === 'Canceled review' && item.canceled === true));

  const team = list.items.find(item => item.title === 'Team').id;
  const filtered = await runWorker('calendar_agenda', { ...range, calendar_ids: [team], query: 'LAB' });
  assert.deepEqual(filtered.result.items.map(item => item.title), ['Team offsite']);
  assert.equal(filtered.result.items[0].location, undefined);

  await assert.rejects(runWorker('calendar_agenda', { ...range, calendar_ids: ['cal_missing'] }), /CALENDAR_NOT_FOUND/);
});
