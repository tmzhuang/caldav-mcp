import { afterEach, describe, expect, it, vi } from 'vitest';

import { buildSeriesId } from '../src/entity-id.js';
import {
  connect,
  dataOf,
  FakeCalDav,
  textOf,
  type Connected,
  type FakeOptions,
} from './harness.js';

/**
 * Repeating tasks: creating them, changing their rule, and finishing one date.
 *
 * The stored result matters more than the answer here. DAVx5 deletes a
 * RECURRENCE-ID it finds beside a task, so every case checks that the series
 * is still one VTODO.
 */
const WORK = '/tester/work/';
const ID = buildSeriesId('vtodo', WORK, 't.ics');

function task(lines: string[], extra: string[] = []): string {
  return [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//t//EN',
    'BEGIN:VTODO',
    'UID:t@example.net',
    'DTSTAMP:20260101T000000Z',
    'SUMMARY:Water the plants',
    ...lines,
    'END:VTODO',
    ...extra,
    'END:VCALENDAR',
    '',
  ].join('\r\n');
}

let fake: FakeCalDav;
let session: Connected | undefined;

afterEach(async () => {
  await session?.close();
  session = undefined;
  vi.unstubAllGlobals();
});

async function start(ics?: string, options: FakeOptions = {}): Promise<void> {
  fake = new FakeCalDav(options);
  fake.install();
  if (ics !== undefined) fake.seed('work', 't.ics', ics);
  session = await connect({ timezone: 'America/Toronto' }, 'accept');
}

function call(name: string, args: Record<string, unknown>): Promise<unknown> {
  return session!.client.callTool({ name, arguments: args });
}

async function refused(
  name: string,
  args: Record<string, unknown>
): Promise<string> {
  const result = (await call(name, args)) as { isError?: boolean };
  expect(result.isError).toBe(true);
  return textOf(result);
}

const series = (): string => fake.stored('work', 't.ics') ?? '';

function copies(): string[] {
  return fake
    .names('work')
    .filter((name) => name !== 't.ics')
    .map((name) => fake.stored('work', name) ?? '');
}

/** The value of a property, with its parameters, from the VTODO alone. */
function line(ics: string, name: string): string | undefined {
  const todo = ics.slice(ics.indexOf('BEGIN:VTODO'), ics.indexOf('END:VTODO'));
  return new RegExp(`^${name}([;:].*?)\\r?$`, 'm').exec(todo)?.[1];
}

function expectOneTodo(): void {
  expect(series().match(/BEGIN:VTODO/g)).toHaveLength(1);
  expect(series()).not.toContain('RECURRENCE-ID');
}

const TZ = ';TZID=America/Toronto:';

describe('finishing one date of a repeating task', () => {
  it.each([
    ['weekly', '20270104T090000', 'FREQ=WEEKLY', '20270111T090000'],
    [
      'every three months',
      '20270115T090000',
      'FREQ=MONTHLY;INTERVAL=3',
      '20270415T090000',
    ],
    [
      'the last day of the month',
      '20270131T090000',
      'FREQ=MONTHLY;BYMONTHDAY=-1',
      '20270228T090000',
    ],
    [
      'the 31st, skipping months without one',
      '20270131T090000',
      'FREQ=MONTHLY',
      '20270331T090000',
    ],
    [
      'two weekdays',
      '20270104T090000',
      'FREQ=WEEKLY;BYDAY=MO,TH',
      '20270107T090000',
    ],
    // The clocks change on 14 March 2027; nine o'clock stays nine o'clock.
    ['a clock change', '20270313T090000', 'FREQ=DAILY', '20270314T090000'],
  ])('moves on: %s', async (_label, due, rule, next) => {
    await start(
      task([`DTSTART${TZ}${due}`, `DUE${TZ}${due}`, `RRULE:${rule}`])
    );
    const result = dataOf(await call('complete_task', { id: ID }));
    expect(result.series_continues).toBe(true);
    expect(result.id).toBe(ID);
    expect(line(series(), 'DTSTART')).toBe(`${TZ}${next}`);
    expect(line(series(), 'DUE')).toBe(`${TZ}${next}`);
    expect(line(series(), 'STATUS')).toBe(':NEEDS-ACTION');
    expect(line(series(), 'RRULE')).toBe(`:${rule}`);
    expectOneTodo();

    const [copy, ...others] = copies();
    expect(others).toEqual([]);
    expect(line(copy!, 'DUE')).toBe(`${TZ}${due}`);
    expect(line(copy!, 'STATUS')).toBe(':COMPLETED');
    expect(line(copy!, 'COMPLETED')).toBeDefined();
    expect(line(copy!, 'RRULE')).toBeUndefined();
    expect(line(copy!, 'UID')).not.toBe(':t@example.net');
    expect(copy!.match(/^UID/gm)).toHaveLength(1);
    const read = dataOf(await call('get_task', { id: result.completed_id }));
    expect((read.task as { summary: string }).summary).toBe('Water the plants');
  });

  it('keeps dates, floating times and UTC times in the form they had', async () => {
    for (const [due, next] of [
      [';VALUE=DATE:20270104', ';VALUE=DATE:20270111'],
      [':20270104T090000', ':20270111T090000'],
      [':20270104T140000Z', ':20270111T140000Z'],
    ]) {
      await start(task([`DTSTART${due}`, `DUE${due}`, 'RRULE:FREQ=WEEKLY']));
      dataOf(await call('complete_task', { id: ID }));
      expect(line(series(), 'DTSTART')).toBe(next);
      expect(line(series(), 'DUE')).toBe(next);
      expect(line(copies()[0]!, 'DUE')).toBe(due);
      await session?.close();
    }
  });

  it('works for a task with a due date and no start', async () => {
    await start(task(['DUE;VALUE=DATE:20270104', 'RRULE:FREQ=WEEKLY']));
    dataOf(await call('complete_task', { id: ID }));
    expect(line(series(), 'DUE')).toBe(';VALUE=DATE:20270111');
    expect(line(series(), 'DTSTART')).toBeUndefined();
  });

  it('keeps the time between start and due, and moves a fixed reminder', async () => {
    await start(
      task([
        `DTSTART${TZ}20270104T090000`,
        `DUE${TZ}20270105T170000`,
        'RRULE:FREQ=WEEKLY',
        'BEGIN:VALARM',
        'ACTION:DISPLAY',
        'DESCRIPTION:x',
        'TRIGGER;VALUE=DATE-TIME:20270104T130000Z',
        'END:VALARM',
        'BEGIN:VALARM',
        'ACTION:DISPLAY',
        'DESCRIPTION:y',
        'TRIGGER:-PT15M',
        'END:VALARM',
      ])
    );
    dataOf(await call('complete_task', { id: ID }));
    expect(line(series(), 'DUE')).toBe(`${TZ}20270112T170000`);
    expect(series()).toContain('TRIGGER;VALUE=DATE-TIME:20270111T130000Z');
    expect(series()).toContain('TRIGGER:-PT15M');
    expect(copies()[0]).not.toContain('VALARM');
  });

  it('counts COUNT down and finishes the series with its last date', async () => {
    await start(
      task([
        'DTSTART;VALUE=DATE:20270104',
        'DUE;VALUE=DATE:20270104',
        'RRULE:FREQ=WEEKLY;COUNT=2',
      ])
    );
    dataOf(await call('complete_task', { id: ID }));
    expect(line(series(), 'RRULE')).toBe(':FREQ=WEEKLY;COUNT=1');
    const last = dataOf(await call('complete_task', { id: ID }));
    expect(last.series_continues).toBeUndefined();
    expect(last.completed_id).toBeUndefined();
    expect(line(series(), 'STATUS')).toBe(':COMPLETED');
    expect(line(series(), 'DUE')).toBe(';VALUE=DATE:20270111');
    expect(copies()).toHaveLength(1);
  });

  it('counts the excluded dates it passes against COUNT', async () => {
    await start(
      task([
        'DTSTART;VALUE=DATE:20270104',
        'DUE;VALUE=DATE:20270104',
        'RRULE:FREQ=WEEKLY;COUNT=5',
        'EXDATE;VALUE=DATE:20270111,20270118',
      ])
    );
    dataOf(await call('complete_task', { id: ID }));
    expect(line(series(), 'DUE')).toBe(';VALUE=DATE:20270125');
    expect(line(series(), 'RRULE')).toBe(':FREQ=WEEKLY;COUNT=2');
  });

  it.each([
    // 09:00 in Toronto on 11 January is 14:00 UTC.
    ['includes a date exactly at', '20270111T140000Z', 'NEEDS-ACTION'],
    ['excludes a date just after', '20270111T135959Z', 'COMPLETED'],
  ])('%s UNTIL', async (_label, until, status) => {
    await start(
      task([
        `DTSTART${TZ}20270104T090000`,
        `DUE${TZ}20270104T090000`,
        `RRULE:FREQ=WEEKLY;UNTIL=${until}`,
      ])
    );
    dataOf(await call('complete_task', { id: ID }));
    expect(line(series(), 'STATUS')).toBe(`:${status}`);
    expect(copies()).toHaveLength(status === 'COMPLETED' ? 0 : 1);
  });

  it('excludes a later date when an earlier one is still open', async () => {
    await start(
      task([
        'DTSTART;VALUE=DATE:20270104',
        'DUE;VALUE=DATE:20270104',
        'RRULE:FREQ=WEEKLY;COUNT=5',
      ])
    );
    const listed = dataOf(
      await call('list_tasks', { from: '2027-01-01', to: '2027-02-28' })
    ).tasks as { id: string }[];
    expect(listed).toHaveLength(5);
    dataOf(await call('complete_task', { id: listed[1]!.id }));
    expect(line(series(), 'DUE')).toBe(';VALUE=DATE:20270104');
    expect(line(series(), 'EXDATE')).toBe(';VALUE=DATE:20270111');
    expect(line(series(), 'RRULE')).toBe(':FREQ=WEEKLY;COUNT=5');
    expect(line(copies()[0]!, 'DUE')).toBe(';VALUE=DATE:20270111');

    // The same date again is not open any more.
    expect(await refused('complete_task', { id: listed[1]!.id })).toContain(
      'not an open date'
    );
    // And finishing the first one passes over it.
    dataOf(await call('complete_task', { id: listed[0]!.id }));
    expect(line(series(), 'DUE')).toBe(';VALUE=DATE:20270118');
    expect(line(series(), 'RRULE')).toBe(':FREQ=WEEKLY;COUNT=3');
    expect(copies()).toHaveLength(2);
  });

  it('finishes the whole series when asked to, and reopens it', async () => {
    await start(task(['DUE;VALUE=DATE:20270104', 'RRULE:FREQ=WEEKLY']));
    dataOf(await call('complete_task', { id: ID, whole_series: true }));
    expect(line(series(), 'STATUS')).toBe(':COMPLETED');
    expect(copies()).toEqual([]);
    dataOf(await call('complete_task', { id: ID, done: false }));
    expect(line(series(), 'STATUS')).toBe(':NEEDS-ACTION');
  });

  it.each([
    [
      'separately stored occurrences',
      ['DTSTART:20270104T090000Z', 'RRULE:FREQ=WEEKLY'],
      [
        'BEGIN:VTODO',
        'UID:t@example.net',
        'DTSTAMP:20260101T000000Z',
        'RECURRENCE-ID:20270111T090000Z',
        'DTSTART:20270112T090000Z',
        'END:VTODO',
      ],
    ],
    [
      'extra dates',
      [
        'DTSTART:20270104T090000Z',
        'RRULE:FREQ=WEEKLY',
        'RDATE:20270106T090000Z',
      ],
      [],
    ],
    [
      'a start and due date of different types',
      [
        'DTSTART;VALUE=DATE:20270104',
        'DUE:20270104T090000Z',
        'RRULE:FREQ=WEEKLY',
      ],
      [],
    ],
  ])('refuses %s and writes nothing', async (_label, lines, extra) => {
    await start(task(lines, extra));
    const before = series();
    expect(await refused('complete_task', { id: ID })).toContain(
      'Nothing was written'
    );
    expect(series()).toBe(before);
    expect(copies()).toEqual([]);
  });
});

const failing = (status: number, deletes = false): FakeOptions => ({
  failWith: (method, path) =>
    (method === 'PUT' && path.endsWith('/t.ics')) ||
    (deletes && method === 'DELETE')
      ? { status }
      : undefined,
});

describe('a series that could not be moved on', () => {
  const ics = task(['DUE;VALUE=DATE:20270104', 'RRULE:FREQ=WEEKLY']);
  it.each([412, 403])('takes the copy back after a %i', async (status) => {
    await start(ics, failing(status));
    await refused('complete_task', { id: ID });
    expect(series()).toBe(ics);
    expect(copies()).toEqual([]);
  });

  it('keeps the copy when the outcome is unknown, and says so', async () => {
    await start(ics, failing(504));
    const text = await refused('complete_task', { id: ID });
    expect(text).toContain('did not say whether');
    expect(text).toContain('Do not repeat the call');
    expect(copies()).toHaveLength(1);
  });

  it('names the copy it could not take back', async () => {
    await start(ics, failing(403, true));
    const text = await refused('complete_task', { id: ID });
    expect(text).toContain('could not be taken back');
    expect(copies()).toHaveLength(1);
  });
});

describe('the rule of a task', () => {
  it('creates a repeating task anchored on its due date', async () => {
    await start();
    dataOf(
      await call('create_task', {
        calendar_id: WORK,
        summary: 'Bins',
        due: '2027-01-04T09:00:00',
        recurrence: 'FREQ=WEEKLY;BYDAY=MO',
      })
    );
    const [stored] = copies();
    expect(line(stored!, 'DUE')).toBe(`${TZ}20270104T090000`);
    expect(line(stored!, 'DTSTART')).toBe(`${TZ}20270104T090000`);
    expect(line(stored!, 'RRULE')).toBe(':FREQ=WEEKLY;BYDAY=MO');
  });

  it.each([
    ['no due date', {}],
    ['a start', { due: '2027-01-04', start: '2027-01-03' }],
    ['a due date the rule misses', { due: '2027-01-05' }],
  ])('refuses to create one with %s', async (_label, dates) => {
    await start();
    expect(
      await refused('create_task', {
        calendar_id: WORK,
        summary: 'Bins',
        recurrence: 'FREQ=WEEKLY;BYDAY=MO',
        ...dates,
      })
    ).toContain('Nothing was written');
    expect(copies()).toEqual([]);
  });

  it('replaces a rule rather than adding a second one', async () => {
    await start(
      task([
        `DTSTART${TZ}20270104T090000`,
        `DUE${TZ}20270104T090000`,
        'RRULE:FREQ=WEEKLY',
      ])
    );
    dataOf(await call('update_task', { id: ID, recurrence: 'FREQ=DAILY' }));
    expect(series().match(/^RRULE/gm)).toEqual(['RRULE']);
    expect(line(series(), 'RRULE')).toBe(':FREQ=DAILY');
    expect(line(series(), 'DUE')).toBe(`${TZ}20270104T090000`);
  });

  it('makes a plain task repeat, and stops it again', async () => {
    await start(task(['DUE;VALUE=DATE:20270104']));
    dataOf(await call('update_task', { id: ID, recurrence: 'FREQ=DAILY' }));
    expect(line(series(), 'DTSTART')).toBe(';VALUE=DATE:20270104');
    dataOf(await call('update_task', { id: ID, recurrence: null }));
    expect(line(series(), 'RRULE')).toBeUndefined();
    expect(line(series(), 'DUE')).toBe(';VALUE=DATE:20270104');
  });

  it('refuses a rule for a task without a due date', async () => {
    await start(task([]));
    expect(
      await refused('update_task', { id: ID, recurrence: 'FREQ=DAILY' })
    ).toContain('needs a due date');
  });

  it('moves the start with the due date', async () => {
    await start(
      task([
        `DTSTART${TZ}20270104T090000`,
        `DUE${TZ}20270104T100000`,
        'RRULE:FREQ=WEEKLY',
      ])
    );
    dataOf(await call('update_task', { id: ID, due: '2027-01-06T18:00:00' }));
    expect(line(series(), 'DUE')).toBe(`${TZ}20270106T180000`);
    expect(line(series(), 'DTSTART')).toBe(`${TZ}20270106T170000`);
  });

  it('refuses to remove the due date of a repeating task', async () => {
    await start(task(['DUE;VALUE=DATE:20270104', 'RRULE:FREQ=WEEKLY']));
    const before = series();
    await refused('update_task', { id: ID, due: null });
    expect(series()).toBe(before);
  });
});
