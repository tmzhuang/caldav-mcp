import { z } from 'zod';
import type { McpServer } from '@modelcontextprotocol/server';
import {
  orderedResourceKey,
  type Approver,
  type ConfirmationStore,
} from 'mcp-approval';

import { escapeInvisible } from '../analyze.js';
import { CalDavApiError } from '../api.js';
import { resourceUrl } from '../calendars.js';
import { listEntries, listUndatedTasks, type ToolContext } from '../entries.js';
import { buildSeriesId, parseEntityId } from '../entity-id.js';
import { PreconditionFailedError, ToolInputError } from '../errors.js';
import {
  ICAL,
  componentsOf,
  readTime,
  splitSeries,
  writeTime,
} from '../ical.js';
import {
  notes,
  shapedTask,
  truncated,
  untrustedFields,
} from '../output-schema.js';
import { parseRecurrenceId } from '../recurrence.js';
import {
  errorResult,
  fencedUntrustedResult,
  fittedListingResult,
  ownWordsResult,
  run,
  untrustedResult,
} from '../result.js';
import {
  markDone,
  markOpen,
  repeats,
  rollTask,
  ruleFitsDate,
  writeDueOfSeries,
} from '../rolling.js';
import {
  afterParam,
  alarmsParam,
  calendarRefParam,
  calendarsParam,
  categoriesParam,
  confirmTokenParam,
  entityIdParam,
  instantParam,
  limitParam,
  recurrenceParam,
  summaryParam,
  textParam,
  timezoneParam,
} from '../schema.js';
import { isCompleted } from '../shape.js';
import { parseInstant } from '../time.js';
import {
  applyAlarms,
  applyCommonFields,
  commit,
  createEntry,
  loadForWrite,
  writableCalendarOf,
  type LoadedEntry,
} from '../write.js';
import {
  CREATE,
  DELETE,
  READ_ONLY,
  REPLACE,
  SET_STATE,
} from './annotations.js';
import { loadEntry, resolveWindow } from './common.js';
import { setRecurrence } from './events-write.js';

/**
 * VTODO: tasks.
 *
 * Kept as its own tool set rather than folded into the event tools with a
 * `component` parameter. A task is a different shape — it has a due date and a
 * completion state where an event has a start and an end — and a schema that
 * has to describe both ends up with every field optional, which tells a model
 * nothing about what it may send.
 */
/**
 * The note a windowed task listing adds when the server returned tasks without
 * a start or due date. RFC 4791 9.9 matches such a task through CREATED or
 * COMPLETED, or always, so the server does return them; no window can place
 * them, so they are not listed. The note says only what the server returned.
 */
function undatedHint(
  count: number,
  includeCompleted: boolean | undefined
): string | undefined {
  if (count === 0) return undefined;
  const tasks = `${count}${includeCompleted === true ? '' : ' open'} task${count === 1 ? '' : 's'}`;
  const flags =
    includeCompleted === true
      ? '`undated: true` and `include_completed: true`'
      : '`undated: true`';
  return (
    `The server also returned ${tasks} without a start or due date. No time ` +
    `range can place them, so they are not in \`tasks\`; call list_tasks ` +
    `with ${flags} to list them.`
  );
}

export function registerTaskReadTools(
  server: McpServer,
  context: ToolContext
): void {
  server.registerTool(
    'list_tasks',
    {
      title: 'List tasks',
      description:
        'Tasks with a start or due date inside a time range. A task with ' +
        'neither has no place in a window: the server may well return it, but ' +
        'a windowed listing leaves it out and says how many it was given. Set ' +
        '`undated` to list exactly those instead.',
      inputSchema: z.object({
        from: instantParam.optional(),
        to: instantParam.optional(),
        timezone: timezoneParam,
        calendars: calendarsParam,
        include_completed: z
          .boolean()
          .optional()
          .describe('Defaults to false, which leaves completed tasks out.'),
        undated: z
          .boolean()
          .optional()
          .describe(
            'List only the tasks that have neither a start nor a due date, ' +
              'which a windowed listing leaves out. Takes no time range: it ' +
              'cannot be combined with `from`, `to` or `timezone`.'
          ),
        limit: limitParam,
        after: afterParam,
      }),
      annotations: READ_ONLY,
      outputSchema: z.object({
        ...untrustedFields,
        tasks: z.array(shapedTask),
        count: z.number().int(),
        window: z.object({ from: z.string(), to: z.string() }).optional(),
        notes,
        truncated,
      }),
    },
    async (args) =>
      run(async () => {
        const registry = await context.discovery.registry();
        if (
          args.undated === true &&
          (args.from !== undefined ||
            args.to !== undefined ||
            args.timezone !== undefined)
        ) {
          // Refused rather than ignored: a `from` that quietly did nothing
          // would read as "no tasks in that range" when it meant "no range".
          throw new ToolInputError(
            'caldav-mcp: `undated` lists tasks that have no date, so it takes ' +
              'no time range. Leave out `from`, `to` and `timezone`, or leave ' +
              'out `undated`.'
          );
        }
        const window =
          args.undated === true
            ? undefined
            : resolveWindow(args, context.config);
        const calendars = registry.resolveMany(args.calendars);
        const limit = args.limit ?? context.config.maxEntries;
        const listing =
          window === undefined
            ? await listUndatedTasks(context, {
                calendars,
                limit,
                after: args.after,
                includeCompleted: args.include_completed === true,
              })
            : await listEntries(context, {
                kind: 'vtodo',
                calendars,
                from: window.from,
                to: window.to,
                limit,
                after: args.after,
                includeCompleted: args.include_completed === true,
              });
        const hint =
          window === undefined
            ? undefined
            : undatedHint(listing.undatedTasks ?? 0, args.include_completed);
        return fittedListingResult(
          listing,
          (page) => ({
            tasks: page.entries,
            count: page.entries.length,
            ...(window === undefined
              ? {}
              : {
                  window: {
                    from: window.from.toISOString(),
                    to: window.to.toISOString(),
                  },
                }),
            ...(hint === undefined && page.notes.length === 0
              ? {}
              : {
                  notes: [...(hint === undefined ? [] : [hint]), ...page.notes],
                }),
            ...(page.truncated === undefined
              ? {}
              : { truncated: page.truncated }),
          }),
          window === undefined
            ? 'Name fewer calendars in `calendars`, or ask for a smaller `limit`.'
            : undefined
        );
      })
  );

  server.registerTool(
    'get_task',
    {
      title: 'Read one task in full',
      description:
        'The complete task behind an id from list_tasks, with its untruncated ' +
        'description and every reminder.',
      inputSchema: z.object({ id: entityIdParam }),
      annotations: READ_ONLY,
      outputSchema: z.object({
        ...untrustedFields,
        task: shapedTask,
        notes,
      }),
    },
    async ({ id }) =>
      run(async () => {
        const registry = await context.discovery.registry();
        const entity = parseEntityId(id, 'vtodo', registry);
        const loaded = await loadEntry(context, entity, registry);
        return fencedUntrustedResult(
          {
            task: loaded.shaped.entry,
            ...(loaded.notes.length > 0 ? { notes: loaded.notes } : {}),
          },
          loaded.shaped.fenced,
          loaded.shaped.warnings
        );
      })
  );
}

export function registerTaskWriteTools(
  server: McpServer,
  context: ToolContext,
  confirmations: ConfirmationStore,
  approval: Approver
): void {
  server.registerTool(
    'create_task',
    {
      title: 'Create a task',
      description:
        'Adds a task to a calendar that accepts them. list_calendars reports ' +
        'which do — a collection created for events only will refuse a task, ' +
        'and this server checks before writing rather than passing the ' +
        'server’s refusal back.',
      inputSchema: z.object({
        calendar_id: calendarRefParam,
        summary: summaryParam,
        due: instantParam.optional().describe('When it is due.'),
        start: instantParam.optional().describe('When work on it can begin.'),
        timezone: timezoneParam,
        description: textParam('Longer text.'),
        priority: z
          .number()
          .int()
          .min(0)
          .max(9)
          .optional()
          .describe(
            '1 is highest, 9 lowest, 0 undefined — as RFC 5545 has it.'
          ),
        categories: categoriesParam,
        alarms: alarmsParam,
        recurrence: recurrenceParam.describe(
          'Makes the task repeat: a raw RRULE, e.g. "FREQ=WEEKLY;BYDAY=MO". ' +
            'Needs `due`, which is the first date and has to be one the rule ' +
            'lands on; leave `start` out.'
        ),
      }),
      annotations: CREATE,
      outputSchema: z.object({
        created: z.literal(true),
        id: z.string(),
        uid: z.string(),
        calendar: z.string(),
        etag: z.string().optional(),
      }),
    },
    async (args) =>
      run(async () => {
        const registry = await context.discovery.registry();
        const calendar = registry.resolve(args.calendar_id);
        if (args.recurrence !== undefined) {
          if (args.due === undefined || args.start !== undefined) {
            throw new ToolInputError(
              'caldav-mcp: a repeating task needs `due` and takes no `start`: ' +
                'its rule counts from the due date. Nothing was written.'
            );
          }
        }
        const created = await createEntry(
          context,
          calendar,
          'vtodo',
          (component) => {
            if (args.start !== undefined) {
              const start = parseInstant(
                args.start,
                'start',
                context.config.timezone,
                args.timezone
              );
              writeTime(component, 'dtstart', {
                instant: start.instant,
                zone: start.zone,
                allDay: start.allDay,
              });
            }
            if (args.due !== undefined) {
              const due = parseInstant(
                args.due,
                'due',
                context.config.timezone,
                args.timezone
              );
              writeTime(component, 'due', {
                instant: due.instant,
                zone: due.zone,
                allDay: due.allDay,
              });
              if (args.recurrence !== undefined) {
                writeDueOfSeries(component, due, context.config.timezone);
                setRecurrence(component, args.recurrence);
                assertRuleFits(component, context.config.timezone);
              }
            }
            applyCommonFields(component, {
              summary: args.summary,
              description: args.description,
              categories: args.categories,
            });
            if (args.priority !== undefined) {
              component.updatePropertyWithValue('priority', args.priority);
            }
            applyAlarms(component, args.alarms, context.config.timezone);
          }
        );
        return ownWordsResult({
          created: true,
          id: buildSeriesId('vtodo', calendar.path, created.resourceName),
          uid: created.uid,
          calendar: calendar.path,
          ...(created.etag === undefined ? {} : { etag: created.etag }),
        });
      })
  );

  server.registerTool(
    'update_task',
    {
      title: 'Change a task',
      description:
        'Changes the fields named and leaves everything else as it was. Pass ' +
        'null to clear a field. Guarded by the entry’s ETag. To mark a task ' +
        'done use complete_task, which records the completion time as well.',
      inputSchema: z.object({
        id: entityIdParam,
        summary: summaryParam.optional(),
        due: instantParam
          .nullish()
          .describe(
            'When it is due. Pass null to remove it, leave it out to keep it.'
          ),
        start: instantParam
          .nullish()
          .describe(
            'When work on it can begin. Pass null to remove it, leave it out ' +
              'to keep it; refused while a recurrence rule or a duration ' +
              'depends on it.'
          ),
        timezone: timezoneParam,
        description: textParam('Longer text.'),
        priority: z.number().int().min(0).max(9).optional(),
        percent_complete: z.number().int().min(0).max(100).optional(),
        categories: categoriesParam,
        alarms: alarmsParam,
        recurrence: recurrenceParam
          .nullable()
          .describe(
            'A raw RRULE that replaces the task’s rule. Needs a due date the ' +
              'rule lands on. Pass null to stop the task repeating, leave it ' +
              'out to keep the rule. On a repeating task a new `due` moves the ' +
              'start with it.'
          ),
      }),
      annotations: REPLACE,
      outputSchema: z.object({
        ...untrustedFields,
        written: z.literal(true),
        id: z.string(),
        etag: z.string().optional(),
        alarms_preserved: z.number().int().optional(),
        task: shapedTask,
        notes,
      }),
    },
    async (args) =>
      run(async () => {
        const registry = await context.discovery.registry();
        const entity = parseEntityId(args.id, 'vtodo', registry);
        const loaded = await loadForWrite(context, entity, 'entire_series');
        const target = loaded.target;

        if (args.recurrence !== undefined) assertNoOverrides(loaded);
        if (args.recurrence === null) {
          for (const name of ['rrule', 'rdate', 'exdate']) {
            target.removeAllProperties(name);
          }
        }
        if (typeof args.recurrence === 'string' && args.start !== undefined) {
          throw new ToolInputError(
            'caldav-mcp: a new rule counts from the due date, so it cannot be ' +
              'combined with `start`. Nothing was written.'
          );
        }

        if (args.start === null) {
          // RFC 5545 anchors a rule at DTSTART and a DURATION needs one, so
          // removing the start alone would leave either meaningless. Refused
          // before anything is written.
          if (
            ['rrule', 'rdate', 'duration'].some(
              (name) => target.getFirstProperty(name) !== null
            )
          ) {
            throw new ToolInputError(
              'caldav-mcp: this task has a recurrence rule or a duration that ' +
                'depends on its start, so the start cannot be removed on its ' +
                'own. Nothing was written. Change the start instead, or pass ' +
                '`recurrence: null` to stop the task repeating.'
            );
          }
          target.removeAllProperties('dtstart');
        } else if (args.start !== undefined) {
          const start = parseInstant(
            args.start,
            'start',
            context.config.timezone,
            args.timezone
          );
          writeTime(target, 'dtstart', {
            instant: start.instant,
            zone: start.zone,
            allDay: start.allDay,
          });
        }
        const repeating =
          typeof args.recurrence === 'string' ||
          target.getFirstProperty('rrule') !== null;
        if (args.due === null) {
          if (repeating) {
            throw new ToolInputError(
              'caldav-mcp: this task repeats, and a repeating task needs its ' +
                'due date. Nothing was written. Pass `recurrence: null` as ' +
                'well to stop it repeating.'
            );
          }
          target.removeAllProperties('due');
        } else if (args.due !== undefined) {
          const due = parseInstant(
            args.due,
            'due',
            context.config.timezone,
            args.timezone
          );
          if (repeating && args.start === undefined) {
            writeDueOfSeries(target, due, context.config.timezone);
          } else {
            writeTime(target, 'due', {
              instant: due.instant,
              zone: due.zone,
              allDay: due.allDay,
            });
          }
        }
        if (typeof args.recurrence === 'string') {
          const due = readTime(target, 'due', context.config.timezone);
          if (due === undefined) {
            throw new ToolInputError(
              'caldav-mcp: a repeating task needs a due date. Nothing was ' +
                'written. Pass `due` as well.'
            );
          }
          if (args.due === undefined) {
            const property = target.getFirstProperty('due') as ICAL.Property;
            const start = new ICAL.Property(property.toJSON(), target);
            target.removeAllProperties('dtstart');
            target.addProperty(renamed(start, 'dtstart'));
          }
          target.removeAllProperties('rrule');
          setRecurrence(target, args.recurrence);
        }
        if (
          typeof args.recurrence === 'string' ||
          (repeating && args.due !== undefined)
        ) {
          assertRuleFits(target, context.config.timezone);
        }
        applyCommonFields(target, {
          summary: args.summary,
          description: args.description,
          categories: args.categories,
        });
        if (args.priority !== undefined) {
          target.updatePropertyWithValue('priority', args.priority);
        }
        if (args.percent_complete !== undefined) {
          target.updatePropertyWithValue(
            'percent-complete',
            args.percent_complete
          );
        }
        const preserved = applyAlarms(
          target,
          args.alarms,
          context.config.timezone
        );

        const result = await commit(context, loaded);
        const fresh = await loadEntry(context, entity, registry);
        return untrustedResult({
          written: true,
          id: args.id,
          ...(result.etag === undefined ? {} : { etag: result.etag }),
          ...(preserved > 0 ? { alarms_preserved: preserved } : {}),
          task: fresh.shaped.entry,
          ...(fresh.notes.length > 0 ? { notes: fresh.notes } : {}),
        });
      })
  );

  server.registerTool(
    'complete_task',
    {
      title: 'Mark a task done, or reopen it',
      description:
        'Marks a task done and records the completion time. For a repeating ' +
        'task this finishes one date: the finished date is kept as a completed ' +
        'task of its own, and the series moves on to its next open date. ' +
        'Without an occurrence id that is the earliest open date. Pass ' +
        '`done: false` to reopen a completed task.',
      inputSchema: z.object({
        id: entityIdParam,
        done: z
          .boolean()
          .optional()
          .describe('Defaults to true. Pass false to reopen a completed task.'),
        whole_series: z
          .boolean()
          .optional()
          .describe(
            'For a repeating task: finish the whole series, so that it does ' +
              'not come back. Defaults to false, which finishes one date.'
          ),
      }),
      annotations: SET_STATE,
      outputSchema: z.object({
        ...untrustedFields,
        id: z.string(),
        status: z
          .string()
          .describe(
            'What was finished, not the state of a series that goes on.'
          ),
        completed: z.string().optional().describe('ISO 8601.'),
        series_continues: z
          .literal(true)
          .optional()
          .describe('The task repeats, and `task` is its next date.'),
        completed_id: z
          .string()
          .optional()
          .describe('The finished date, kept as a task of its own.'),
        task: shapedTask,
      }),
    },
    async (args) =>
      run(async () => {
        const registry = await context.discovery.registry();
        const entity = parseEntityId(args.id, 'vtodo', registry);
        const loaded = await loadForWrite(context, entity, 'entire_series');
        const target = loaded.target;
        const done = args.done ?? true;
        const now = new Date();

        if (
          done &&
          args.whole_series !== true &&
          repeats(target) &&
          !isCompleted(target)
        ) {
          const roll = rollTask(componentsOf(loaded.root, 'vtodo'), {
            now,
            fallbackZone: context.config.timezone,
            ...(entity.recurrenceId === undefined
              ? {}
              : {
                  wanted: parseRecurrenceId(
                    entity.recurrenceId,
                    context.config.timezone
                  ).instant,
                }),
          });
          const completedId =
            roll.kind === 'last'
              ? undefined
              : await commitRoll(context, loaded, roll.copy);
          if (roll.kind === 'last') await commit(context, loaded);
          // The id of the finished date names nothing any more; the series does.
          const seriesId = buildSeriesId(
            'vtodo',
            entity.calendarPath,
            entity.resourceName
          );
          const fresh = await loadEntry(
            context,
            parseEntityId(seriesId, 'vtodo', registry),
            registry
          );
          return untrustedResult({
            id: seriesId,
            status: 'COMPLETED',
            completed: now.toISOString(),
            ...(completedId === undefined
              ? {}
              : { series_continues: true, completed_id: completedId }),
            task: fresh.shaped.entry,
          });
        }

        if (done) markDone(target, now);
        else markOpen(target);

        await commit(context, loaded);
        const fresh = await loadEntry(context, entity, registry);
        return untrustedResult({
          id: args.id,
          status: done ? 'COMPLETED' : 'NEEDS-ACTION',
          ...(done ? { completed: now.toISOString() } : {}),
          task: fresh.shaped.entry,
        });
      })
  );

  server.registerTool(
    'delete_task',
    {
      title: 'Delete a task',
      description:
        'Removes a task. A CalDAV server keeps no history: this cannot be ' +
        'undone. To mark a task done instead, use complete_task.',
      inputSchema: z.object({
        id: entityIdParam,
        confirm_token: confirmTokenParam,
      }),
      annotations: DELETE,
      outputSchema: z.object({ deleted: z.literal(true), id: z.string() }),
    },
    async (args, mcp) =>
      run(async () => {
        const registry = await context.discovery.registry();
        const entity = parseEntityId(args.id, 'vtodo', registry);
        // Before the dialog: nobody is asked to approve what cannot be done.
        writableCalendarOf(registry, entity);

        const outcome = await approval.requestApproval(
          server,
          mcp,
          confirmations,
          {
            what: 'delete a task',
            consequence:
              'A CalDAV server keeps no version history. Once it is gone ' +
              'there is nothing to restore it from. If the task is finished ' +
              'rather than unwanted, complete_task keeps it and marks it done.',
            resourceKey: orderedResourceKey('delete_task', [
              entity.calendarPath,
              entity.resourceName,
            ]),
            token: args.confirm_token,
            toolName: 'delete_task',
            title: 'Delete this task?',
            hint: 'Tick to delete it, leave it to cancel.',
            details: [
              {
                label: 'Calendar',
                value: escapeInvisible(entity.calendarPath),
              },
            ],
          }
        );
        if (outcome.decision === 'rejected') return errorResult(outcome.reason);
        if (outcome.decision === 'declined') {
          return errorResult('The user declined. delete_task deleted nothing.');
        }
        if (outcome.decision === 'pending') return outcome.result;

        const calendar = registry.byPath(entity.calendarPath);
        if (calendar === undefined) {
          throw new ToolInputError(
            'caldav-mcp: that calendar is no longer available.'
          );
        }
        const url = resourceUrl(calendar, entity.resourceName);
        const resource = await context.api.get(url);
        if (resource.etag === undefined) {
          throw new ToolInputError(
            'caldav-mcp: the server did not return a strong ETag for this ' +
              'task, so the deletion cannot be protected against a ' +
              'simultaneous change. Nothing was deleted.'
          );
        }
        await context.api.del(url, resource.etag);
        return ownWordsResult({ deleted: true, id: args.id });
      })
  );
}

function assertNoOverrides(loaded: LoadedEntry): void {
  if (splitSeries(componentsOf(loaded.root, 'vtodo')).overrides.length > 0) {
    throw new ToolInputError(
      'caldav-mcp: some dates of this task are stored as separately edited ' +
        'occurrences, which a changed rule would leave behind. Nothing was ' +
        'written. Change the rule in a calendar client.'
    );
  }
}

function assertRuleFits(task: ICAL.Component, fallbackZone: string): void {
  if (ruleFitsDate(task, fallbackZone)) return;
  throw new ToolInputError(
    'caldav-mcp: the due date is not a date this task’s rule lands on, and ' +
      'clients disagree about what such a task means. Nothing was written. ' +
      'Pass a `due` the rule lands on, or a rule that fits the date.'
  );
}

/** The same value and parameters under another property name. */
function renamed(property: ICAL.Property, name: string): ICAL.Property {
  const json = structuredClone(property.toJSON()) as unknown[];
  return new ICAL.Property([name, ...json.slice(1)] as never);
}

/**
 * Stores the finished date, then moves the series on.
 *
 * In that order, so that a failure in between leaves a finished task too many
 * rather than one that was never recorded. If the server refuses the second
 * write, the first is taken back. If nobody knows whether it went through, as
 * after a timeout, the copy stays: taking it back could erase the only record
 * of a date the series has already left behind.
 */
async function commitRoll(
  context: ToolContext,
  loaded: LoadedEntry,
  copy: ICAL.Component
): Promise<string> {
  const { calendar } = loaded;
  const created = await createEntry(context, calendar, 'vtodo', (component) => {
    for (const property of copy.getAllProperties()) {
      component.addProperty(new ICAL.Property(property.toJSON(), component));
    }
    // A private zone name means nothing without its definition.
    for (const zone of loaded.root.getAllSubcomponents('vtimezone')) {
      component.parent?.addSubcomponent(new ICAL.Component(zone.toJSON()));
    }
  });
  const id = buildSeriesId('vtodo', calendar.path, created.resourceName);
  try {
    await commit(context, loaded);
    return id;
  } catch (error) {
    const refused =
      error instanceof PreconditionFailedError ||
      (error instanceof CalDavApiError &&
        error.status >= 400 &&
        error.status < 500 &&
        error.status !== 408);
    if (!refused) {
      throw new ToolInputError(
        'caldav-mcp: the finished date was stored as a completed task, but ' +
          'the server did not say whether the series moved on to its next ' +
          'date. Do not repeat the call. Read the series again: if it is still ' +
          `at the old date, delete the completed task ${id} and try once more.`
      );
    }
    try {
      const etag = created.etag ?? (await context.api.get(created.url)).etag;
      if (etag === undefined) throw error;
      await context.api.del(created.url, etag);
    } catch {
      throw new ToolInputError(
        'caldav-mcp: the server refused to move the series on, and the ' +
          `completed copy could not be taken back. Delete the task ${id}, ` +
          'then read the series again before trying once more.'
      );
    }
    throw error;
  }
}
