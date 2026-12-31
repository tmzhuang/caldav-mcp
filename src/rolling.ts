import { ToolInputError } from './errors.js';
import { ICAL, splitSeries, writeTime } from './ical.js';
import { guarded } from './ical-guard.js';
import {
  instantOfProperty,
  instantOfTime,
  instantsOfProperty,
  walkableRule,
} from './recurrence.js';

/**
 * Completing one date of a recurring task.
 *
 * Clients record "done this time" in two ways that do not mix. Some add a
 * RECURRENCE-ID override to the series. Tasks.org and Apple Reminders *roll*:
 * the finished date becomes a task of its own and the series moves on to its
 * next date. DAVx5 drops overrides it reads for a task app that has no place
 * for them, and deletes them from the server with the next upload, so rolling
 * is the one form every client keeps. It is also the only one written here.
 *
 * Everything works on the wall clock the series is written in, so a task due
 * at 09:00 stays at 09:00 when the clocks change, and the value keeps the form
 * it had: zoned, UTC, floating or a date.
 */

/** Dates of a rule looked at before the walk gives up and refuses. */
const MAX_SLOTS = 2_000;

const WALK_MS = 2_000;

/** One date a rule generates, with its position among them. */
interface Slot {
  time: ICAL.Time;
  instant: number;
  /** How many dates the rule generates before this one, which is COUNT's unit. */
  index: number;
}

export type Roll =
  /** The series goes on; the finished date is a task of its own. */
  | { kind: 'next'; copy: ICAL.Component }
  /** No date is left, so the series itself is the finished task. */
  | { kind: 'last' };

/** The property a task's rule is anchored on: its start, or else its due date. */
function anchorOf(task: ICAL.Component): ICAL.Property | null {
  return task.getFirstProperty('dtstart') ?? task.getFirstProperty('due');
}

/** Whether completing this task means completing one date of a series. */
export function repeats(task: ICAL.Component): boolean {
  return (
    (task.getFirstProperty('rrule') !== null ||
      task.getFirstProperty('rdate') !== null) &&
    anchorOf(task) !== null
  );
}

function refuse(reason: string): ToolInputError {
  return new ToolInputError(
    `caldav-mcp: ${reason} Nothing was written. Complete this date in a ` +
      'calendar client, or pass `whole_series: true` to finish the series.'
  );
}

function zoneOf(property: ICAL.Property): string | undefined {
  const tzid = property.getParameter('tzid');
  return typeof tzid === 'string' ? tzid : undefined;
}

/** The rule's end as an instant; a bare date includes the whole of that day. */
function untilOf(
  recur: ICAL.Recur,
  zone: string | undefined,
  fallbackZone: string
): number {
  const { until } = recur;
  if (until === null || until === undefined) return Infinity;
  // A UTC end is UTC whatever zone the task is in, which is how RFC 5545 has
  // it written for every zoned series.
  const own = until.zone?.tzid === 'UTC' ? undefined : zone;
  if (!until.isDate) {
    return instantOfTime(until, own, fallbackZone).instant.getTime();
  }
  const next = until.clone();
  next.day += 1;
  return instantOfTime(next, own, fallbackZone).instant.getTime() - 1;
}

/**
 * The dates of a series, first one first, until `visit` returns true.
 *
 * The rule is walked here rather than through `ICAL.RecurExpansion`, because
 * that drops excluded dates without saying so, and COUNT counts them. UNTIL is
 * compared as an instant: ical.js compares a UTC end with a local start field
 * by field, which can lose or add the last date.
 */
function walk(
  task: ICAL.Component,
  fallbackZone: string,
  visit: (slot: Slot) => boolean
): void {
  const anchor = anchorOf(task) as ICAL.Property;
  const rules = task.getAllProperties('rrule');
  const recur = rules[0]?.getFirstValue();
  if (
    rules.length !== 1 ||
    !(recur instanceof ICAL.Recur) ||
    task.getFirstProperty('rdate') !== null
  ) {
    throw refuse(
      'this task repeats by more than one plain recurrence rule, which this ' +
        'server does not move on to its next date.'
    );
  }
  if (!walkableRule(recur)) {
    throw refuse('this task’s recurrence rule cannot be evaluated here.');
  }
  const zone = zoneOf(anchor);
  const start = anchor.getFirstValue() as ICAL.Time;
  const first = instantOfProperty(anchor, fallbackZone).instant.getTime();
  const until = untilOf(recur, zone, fallbackZone);
  const rule = recur.clone();
  rule.until = null;

  guarded(Date.now() + WALK_MS, () => {
    const iterator = rule.iterator(start);
    for (let index = 0; index < MAX_SLOTS; index += 1) {
      const next = iterator.next() as ICAL.Time | null | undefined;
      const time = next?.clone();
      const instant =
        time === undefined
          ? undefined
          : instantOfTime(time, zone, fallbackZone).instant.getTime();
      // The stored date is an occurrence even where the rule does not land on
      // it: that is the date every client shows as the one to be done next.
      if (index === 0 && instant !== first) {
        if (visit({ time: start.clone(), instant: first, index: 0 })) return;
      }
      if (time === undefined || instant === undefined) return;
      if (instant > until) return;
      if (visit({ time, instant, index })) return;
    }
    throw refuse(
      `none of the next ${MAX_SLOTS} dates of this task is open, so its next ` +
        'date could not be found.'
    );
  });
}

/** Whether a task's own date is one its rule generates. */
export function ruleFitsDate(
  task: ICAL.Component,
  fallbackZone: string
): boolean {
  const anchor = anchorOf(task);
  const recur = task.getFirstPropertyValue('rrule');
  if (anchor === null || !(recur instanceof ICAL.Recur)) return true;
  const zone = zoneOf(anchor);
  const first = instantOfProperty(anchor, fallbackZone).instant.getTime();
  if (first > untilOf(recur, zone, fallbackZone)) return false;
  const rule = recur.clone();
  rule.until = null;
  const next = guarded(
    Date.now() + WALK_MS,
    () =>
      rule.iterator(anchor.getFirstValue() as ICAL.Time).next() as
        ICAL.Time | null | undefined
  );
  return (
    next !== null &&
    next !== undefined &&
    instantOfTime(next, zone, fallbackZone).instant.getTime() === first
  );
}

/**
 * Moves a task to one of its dates, keeping the distance from start to due.
 *
 * The value is replaced inside its property, so the zone parameter and any
 * other stay as they were.
 */
function moveTo(task: ICAL.Component, slot: Slot, fallbackZone: string): void {
  const anchor = anchorOf(task) as ICAL.Property;
  const from = anchor.getFirstValue() as ICAL.Time;
  const shiftMs =
    slot.instant - instantOfProperty(anchor, fallbackZone).instant.getTime();
  const due = task.getFirstProperty('due');
  if (due !== null && due !== anchor) {
    const value = due.getFirstValue() as ICAL.Time;
    if (value.isDate !== from.isDate || zoneOf(due) !== zoneOf(anchor)) {
      throw refuse(
        'the start and the due date of this task are written in different ' +
          'ways (a date and a time, or two time zones), so its next date ' +
          'cannot be worked out reliably.'
      );
    }
    const moved = slot.time.clone();
    moved.addDuration(value.subtractDate(from));
    due.setValue(moved);
  }
  anchor.setValue(slot.time.clone());

  // A reminder relative to the task moves with it; one at a fixed time has to
  // be moved, or it stays behind at the date that was just finished.
  for (const alarm of task.getAllSubcomponents('valarm')) {
    const trigger = alarm.getFirstProperty('trigger');
    const at = trigger?.getFirstValue();
    if (trigger === null || !(at instanceof ICAL.Time)) continue;
    trigger.setValue(
      ICAL.Time.fromJSDate(new Date(at.toJSDate().getTime() + shiftMs), true)
    );
  }
}

/** Lowers COUNT by the dates that now lie before the start of the series. */
function consume(task: ICAL.Component, dates: number): void {
  const property = task.getFirstProperty('rrule');
  const recur = property?.getFirstValue();
  if (property === null || !(recur instanceof ICAL.Recur)) return;
  if (!recur.count || dates === 0) return;
  const rule = recur.clone();
  rule.count = recur.count - dates;
  property.setValue(rule);
}

function excludeDate(task: ICAL.Component, slot: Slot): void {
  const anchor = anchorOf(task) as ICAL.Property;
  const exdate = new ICAL.Property('exdate', task);
  exdate.setValue(slot.time.clone());
  const zone = zoneOf(anchor);
  if (zone !== undefined) exdate.setParameter('tzid', zone);
  task.addProperty(exdate);
}

export function markDone(task: ICAL.Component, now: Date): void {
  task.updatePropertyWithValue('status', 'COMPLETED');
  task.updatePropertyWithValue('percent-complete', 100);
  task.updatePropertyWithValue('completed', ICAL.Time.fromJSDate(now, true));
}

export function markOpen(task: ICAL.Component): void {
  task.updatePropertyWithValue('status', 'NEEDS-ACTION');
  task.removeAllProperties('completed');
  task.updatePropertyWithValue('percent-complete', 0);
}

/** What makes a task a series, or this particular stored entry. */
const NOT_COPIED = [
  'uid',
  'rrule',
  'rdate',
  'exdate',
  'sequence',
  'dtstamp',
  'created',
  'last-modified',
];

/**
 * Completes one date of a recurring task, editing `task` in place.
 *
 * `wanted` is the date the caller named; without one it is the earliest that
 * is still open. Completing a later date while an earlier one is open cannot
 * move the series past the earlier one, so that date is excluded instead.
 */
export function rollTask(
  components: readonly ICAL.Component[],
  options: { wanted?: Date | undefined; now: Date; fallbackZone: string }
): Roll {
  const { master: task, overrides } = splitSeries([...components]);
  if (task === undefined || overrides.length > 0) {
    throw refuse(
      'some dates of this task are stored as separately edited occurrences, ' +
        'and moving the series on would lose them.'
    );
  }
  const { fallbackZone, now } = options;
  const excluded = new Set(
    task
      .getAllProperties('exdate')
      .flatMap((property) => instantsOfProperty(property, fallbackZone))
      .map((time) => time.instant.getTime())
  );

  const wanted = options.wanted?.getTime();
  let target: Slot | undefined;
  let earlier = false;
  let next: Slot | undefined;
  walk(task, fallbackZone, (slot) => {
    const open = !excluded.has(slot.instant);
    if (target === undefined) {
      if (wanted === undefined ? open : slot.instant === wanted) {
        if (!open) return true;
        target = slot;
        return false;
      }
      if (open) earlier = true;
      return wanted !== undefined && slot.instant > wanted;
    }
    if (!open) return false;
    next = slot;
    return true;
  });
  if (target === undefined) {
    throw new ToolInputError(
      'caldav-mcp: that date is not an open date of this task any more; it ' +
        'may already be done. Nothing was written. List the tasks again.'
    );
  }

  // `toJSON` hands out the live array, so a copy made from it shares state.
  const copy = new ICAL.Component(structuredClone(task.toJSON()));
  for (const name of NOT_COPIED) copy.removeAllProperties(name);
  moveTo(copy, target, fallbackZone);
  copy.removeAllSubcomponents('valarm');
  copy.updatePropertyWithValue('created', ICAL.Time.fromJSDate(now, true));
  markDone(copy, now);

  if (earlier) {
    excludeDate(task, target);
    return { kind: 'next', copy };
  }
  const to: Slot = next ?? target;
  consume(task, to.index);
  moveTo(task, to, fallbackZone);
  if (next === undefined) {
    markDone(task, now);
    return { kind: 'last' };
  }
  markOpen(task);
  return { kind: 'next', copy };
}

/**
 * Sets a repeating task's due date, and moves the start its rule is anchored
 * on by the same distance. Without a start, or when a date becomes a time or
 * the reverse, the start becomes the due date.
 */
export function writeDueOfSeries(
  task: ICAL.Component,
  due: { instant: Date; zone: string | undefined; allDay: boolean },
  fallbackZone: string
): void {
  const oldStart = task.getFirstProperty('dtstart');
  const oldDue = task.getFirstProperty('due');
  let lead = 0;
  if (oldStart !== null && oldDue !== null) {
    const start = instantOfProperty(oldStart, fallbackZone);
    const end = instantOfProperty(oldDue, fallbackZone);
    if (start.allDay === due.allDay && end.allDay === due.allDay) {
      lead = end.instant.getTime() - start.instant.getTime();
    }
  }
  writeTime(task, 'due', due);
  writeTime(task, 'dtstart', {
    ...due,
    instant: new Date(due.instant.getTime() - lead),
  });
}
