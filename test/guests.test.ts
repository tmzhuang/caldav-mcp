import { afterEach, describe, expect, it, vi } from 'vitest';

import { loadConfig } from '../src/config.js';
import { buildSeriesId } from '../src/entity-id.js';
import {
  connect,
  dataOf,
  FakeCalDav,
  textOf,
  type Connected,
} from './harness.js';

const WORK = '/tester/work/';
const ID = buildSeriesId('vevent', WORK, 'e.ics');
const GUEST = 'guest@example.net';

let fake: FakeCalDav;
let session: Connected | undefined;

afterEach(async () => {
  await session?.close();
  session = undefined;
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

async function start(
  lines?: string[],
  config: Parameters<typeof connect>[0] = {}
): Promise<void> {
  fake = new FakeCalDav();
  fake.install();
  if (lines !== undefined) {
    fake.seed(
      'work',
      'e.ics',
      [
        'BEGIN:VCALENDAR',
        'VERSION:2.0',
        'PRODID:-//t//EN',
        'BEGIN:VEVENT',
        'UID:e@example.net',
        'DTSTAMP:20260101T000000Z',
        'DTSTART:20270104T090000Z',
        'DTEND:20270104T100000Z',
        'SUMMARY:Dinner',
        ...lines,
        'END:VEVENT',
        'END:VCALENDAR',
        '',
      ].join('\r\n')
    );
  }
  session = await connect(
    { userEmail: 'me@example.net', guests: [GUEST], ...config },
    'accept'
  );
}

function call(name: string, args: Record<string, unknown>): Promise<unknown> {
  return session!.client.callTool({ name, arguments: args });
}

/** The stored document with folded lines joined. */
function stored(): string {
  const [name] = fake.names('work');
  return (fake.stored('work', name!) ?? '').replace(/\r\n[ \t]/g, '');
}

const NEW = {
  calendar_id: WORK,
  summary: 'Dinner',
  start: '2027-01-04T18:00:00',
};

describe('inviting guests', () => {
  it('creates an event with an organiser and an unanswered guest', async () => {
    await start();
    dataOf(
      await call('create_event', { ...NEW, attendees: ['Guest@Example.net'] })
    );
    expect(stored()).toMatch(/^ORGANIZER:mailto:me@example\.net\r$/m);
    expect(stored()).toMatch(
      /^ATTENDEE;PARTSTAT=ACCEPTED:mailto:me@example\.net\r$/m
    );
    expect(stored()).toMatch(
      /^ATTENDEE;ROLE=REQ-PARTICIPANT;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:guest@example\.net\r$/m
    );
  });

  it.each([
    ['somebody who is not listed', { attendees: ['stranger@example.org'] }, {}],
    ['anybody when nobody is listed', { attendees: [GUEST] }, { guests: [] }],
    [
      'anybody without an own address',
      { attendees: [GUEST] },
      { userEmail: undefined },
    ],
  ])('refuses to invite %s', async (_label, args, config) => {
    await start(undefined, config);
    const result = (await call('create_event', { ...NEW, ...args })) as {
      isError?: boolean;
    };
    expect(result.isError).toBe(true);
    expect(textOf(result)).toContain('Nothing was written');
    expect(fake.names('work')).toEqual([]);
  });

  it('adds a guest to an event, then removes them', async () => {
    await start([]);
    dataOf(await call('update_event', { id: ID, attendees: [GUEST] }));
    expect(stored()).toContain('mailto:guest@example.net');
    dataOf(await call('update_event', { id: ID, attendees: [] }));
    expect(stored()).not.toContain('guest@example.net');
    expect(stored()).toContain('ORGANIZER:mailto:me@example.net');
  });

  it('keeps an answer, and leaves guests outside the list alone', async () => {
    await start([
      'ORGANIZER:mailto:me@example.net',
      'ATTENDEE;PARTSTAT=ACCEPTED:mailto:guest@example.net',
      'ATTENDEE;PARTSTAT=DECLINED:mailto:other@example.org',
    ]);
    dataOf(await call('update_event', { id: ID, attendees: [GUEST] }));
    expect(stored()).toContain('PARTSTAT=ACCEPTED:mailto:guest@example.net');
    dataOf(await call('update_event', { id: ID, attendees: [] }));
    expect(stored()).not.toContain('guest@example.net');
    expect(stored()).toContain('PARTSTAT=DECLINED:mailto:other@example.org');
  });

  it('refuses to change the guests of somebody else’s event', async () => {
    await start(['ORGANIZER:mailto:other@example.org']);
    const before = stored();
    const result = (await call('update_event', {
      id: ID,
      attendees: [GUEST],
    })) as { isError?: boolean };
    expect(result.isError).toBe(true);
    expect(stored()).toBe(before);
  });
});

describe('CALDAV_GUESTS', () => {
  const env = {
    CALDAV_URL: 'https://dav.example.net',
    CALDAV_USERNAME: 'u',
    CALDAV_PASSWORD: 'p',
  };

  it('reads a list in lower case', () => {
    expect(
      loadConfig({ ...env, CALDAV_GUESTS: 'A@Example.net, b@example.net' })
        .guests
    ).toEqual(['a@example.net', 'b@example.net']);
    expect(loadConfig({ ...env }).guests).toEqual([]);
  });

  it('refuses to start on something that is not an address', () => {
    const error = vi.spyOn(console, 'error').mockImplementation(() => {});
    vi.spyOn(process, 'exit').mockImplementation(() => {
      throw new Error('exit');
    });
    expect(() =>
      loadConfig({ ...env, CALDAV_GUESTS: 'a@example.net,hunter2' })
    ).toThrow('exit');
    expect(String(error.mock.calls[0]?.[0])).toContain('entry 2');
    expect(String(error.mock.calls[0]?.[0])).not.toContain('hunter2');
  });
});
