import { z } from 'zod';
import { defineTool, ToolDef, authFor } from '../tool.js';
import { graph, graphAll } from '../http.js';

/** A SharePoint site id looks like host,guid,guid. Anything else could change which address is called. */
export function siteId(s: string): string {
  if (!/^[A-Za-z0-9._,\-]+$/.test(s)) throw new Error(`"${s}" is not a site id. Use sites_search or site_by_url to get one.`);
  return s;
}
const seg = (s: string) => encodeURIComponent(s);

const site = z.string().min(1).describe('A site id from sites_search or site_by_url (host,guid,guid).');
const list = z.string().min(1).describe('A list id from lists_list.');
const fields = z.record(z.string(), z.unknown()).describe('Column values by column name (list_columns shows the names). Person and lookup columns are written by id, e.g. {"OwnerLookupId": 12}.');

const FACETS = ['text', 'number', 'choice', 'boolean', 'dateTime', 'personOrGroup', 'lookup', 'currency', 'calculated', 'hyperlinkOrPicture', 'geolocation', 'term', 'contentApprovalStatus'];
const NOISE = new Set(['Edit', 'ItemChildCount', 'FolderChildCount', '_UIVersionString', 'ContentType', 'AppAuthorLookupId', 'AppEditorLookupId', 'LinkTitleNoMenu', 'LinkTitle', 'Attachments']);
const tidy = (item: any) => ({
  id: item.id,
  web_url: item.webUrl,
  created: item.createdDateTime,
  modified: item.lastModifiedDateTime,
  fields: Object.fromEntries(Object.entries(item.fields ?? {}).filter(([k]) => !k.startsWith('@') && !NOISE.has(k))),
});
const tidyColumn = (c: any) => ({
  id: c.id,
  name: c.name,
  display_name: c.displayName,
  type: FACETS.find((f) => c[f]) ?? 'other',
  description: c.description || undefined,
  required: c.required,
  read_only: c.readOnly,
  indexed: c.indexed,
  unique: c.enforceUniqueValues || undefined,
  choices: c.choice?.choices,
});

// ---- Column definitions -----------------------------------------------------------------------------------------

const COLUMN_TYPES = ['text', 'note', 'number', 'currency', 'boolean', 'date', 'dateTime', 'choice', 'person', 'hyperlink'] as const;
const DECIMALS = ['none', 'one', 'two', 'three', 'four', 'five'] as const;

const columnShape = {
  name: z
    .string()
    .regex(/^[A-Za-z][A-Za-z0-9_]{0,63}$/, 'Letters, digits and _ only, starting with a letter.')
    .describe('The column\'s internal name: letters, digits and _, starting with a letter. It can\'t be changed later; the display name can.'),
  display_name: z.string().min(1).optional().describe('The name people see. Default: the internal name.'),
  type: z
    .enum(COLUMN_TYPES)
    .describe('text (one line), note (several lines), number, currency, boolean (yes/no), date, dateTime, choice, person, or hyperlink.'),
  description: z.string().optional(),
  required: z.boolean().optional(),
  indexed: z.boolean().optional().describe('Index the column, so filtering on it stays fast in big lists.'),
  enforce_unique: z.boolean().optional().describe('No two items may share a value. This also indexes the column.'),
  choices: z.array(z.string().min(1)).min(1).optional().describe('For choice: the values to pick from.'),
  allow_other: z.boolean().optional().describe('For choice: let people type a value that is not in the choices.'),
  multiple: z.boolean().optional().describe('For person: allow more than one person.'),
  max_length: z.number().int().min(1).max(255).optional().describe('For text: the most characters (up to 255).'),
  min: z.number().optional().describe('For number: the smallest value allowed.'),
  max: z.number().optional().describe('For number: the largest value allowed.'),
  decimals: z.number().int().min(0).max(5).optional().describe('For number: how many decimal places to show.'),
  currency_locale: z.string().optional().describe('For currency: a locale that sets the symbol, like en-us (the default) or de-de.'),
};
const columnSpec = z.object(columnShape);
type ColumnSpec = z.infer<typeof columnSpec>;

/** Which type each type-specific option belongs to. */
const OPTION_TYPES: Record<string, ColumnSpec['type'][]> = {
  choices: ['choice'],
  allow_other: ['choice'],
  multiple: ['person'],
  max_length: ['text'],
  min: ['number'],
  max: ['number'],
  decimals: ['number'],
  currency_locale: ['currency'],
};

/** A column spec as a Graph columnDefinition. Throws on an option that doesn't fit the type. */
export function columnDefinition(c: ColumnSpec): Record<string, unknown> {
  for (const [option, types] of Object.entries(OPTION_TYPES)) {
    if ((c as any)[option] !== undefined && !types.includes(c.type)) throw new Error(`Column ${c.name}: ${option} only applies to ${types.join(' or ')} columns.`);
  }
  let facet: Record<string, unknown>;
  switch (c.type) {
    case 'text':
      facet = { text: { allowMultipleLines: false, maxLength: c.max_length ?? 255 } };
      break;
    case 'note':
      facet = { text: { allowMultipleLines: true, linesForEditing: 6 } };
      break;
    case 'number':
      if (c.min !== undefined && c.max !== undefined && c.min > c.max) throw new Error(`Column ${c.name}: min is more than max.`);
      facet = { number: { minimum: c.min, maximum: c.max, decimalPlaces: c.decimals === undefined ? undefined : DECIMALS[c.decimals] } };
      break;
    case 'currency':
      facet = { currency: { locale: c.currency_locale ?? 'en-us' } };
      break;
    case 'boolean':
      facet = { boolean: {} };
      break;
    case 'date':
      facet = { dateTime: { format: 'dateOnly' } };
      break;
    case 'dateTime':
      facet = { dateTime: { format: 'dateTime' } };
      break;
    case 'choice':
      if (!c.choices?.length) throw new Error(`Column ${c.name}: a choice column needs choices.`);
      facet = { choice: { choices: c.choices, allowTextEntry: c.allow_other ?? false, displayAs: 'dropDownMenu' } };
      break;
    case 'person':
      facet = { personOrGroup: { chooseFromType: 'peopleOnly', allowMultipleSelection: c.multiple ?? false } };
      break;
    case 'hyperlink':
      facet = { hyperlinkOrPicture: { isPicture: false } };
      break;
  }
  return {
    name: c.name,
    displayName: c.display_name ?? c.name,
    description: c.description,
    required: c.required,
    indexed: c.enforce_unique ? true : c.indexed,
    enforceUniqueValues: c.enforce_unique,
    ...facet,
  };
}

/** The body of a new list. */
export function newList(a: { display_name: string; description?: string; columns?: ColumnSpec[] }) {
  const names = new Set<string>();
  for (const c of a.columns ?? []) {
    const key = c.name.toLowerCase();
    if (key === 'title') throw new Error('Every list already has a Title column; give your column another name.');
    if (names.has(key)) throw new Error(`Two columns are named ${c.name}.`);
    names.add(key);
  }
  return {
    displayName: a.display_name,
    description: a.description,
    list: { template: 'genericList' },
    columns: a.columns?.length ? a.columns.map(columnDefinition) : undefined,
  };
}

const columnUpdateShape = {
  site_id: site,
  list_id: list,
  column_id: z.string().min(1).describe('The column\'s id, from list_columns.'),
  display_name: z.string().min(1).optional(),
  description: z.string().optional(),
  required: z.boolean().optional(),
  indexed: z.boolean().optional(),
  enforce_unique: z.boolean().optional().describe('No two items may share a value. Turning it on also indexes the column.'),
  hidden: z.boolean().optional().describe('Hide the column from forms and views (its values are kept).'),
  choices: z.array(z.string().min(1)).min(1).optional().describe('For a choice column: the full new list of choices. It replaces the old one; values already in items are kept.'),
  allow_other: z.boolean().optional().describe('For a choice column: let people type a value that is not in the choices.'),
};
type ColumnUpdate = z.infer<z.ZodObject<typeof columnUpdateShape>>;

/** The column properties list_column_update would change (choice settings apart). Throws when nothing would change. */
export function columnChanges(a: ColumnUpdate): Record<string, unknown> {
  const out: Record<string, unknown> = {
    displayName: a.display_name,
    description: a.description,
    required: a.required,
    indexed: a.enforce_unique ? true : a.indexed,
    enforceUniqueValues: a.enforce_unique,
    hidden: a.hidden,
  };
  for (const k of Object.keys(out)) if (out[k] === undefined) delete out[k];
  if (!Object.keys(out).length && a.choices === undefined && a.allow_other === undefined) throw new Error('Nothing to change: give at least one thing to change.');
  return out;
}

export const tools: ToolDef[] = [
  defineTool({
    name: 'sites_search',
    description: 'Find SharePoint sites by name.',
    group: 'sharepoint_read',
    shape: { query: z.string().min(1), top: z.number().int().min(1).max(25).default(10) },
    handler: async (a, ctx) =>
      (await graph(authFor(ctx, 'sharepoint_read'), 'GET', '/sites', { query: { search: a.query, $top: a.top } })).value.map((s: any) => ({
        id: s.id,
        name: s.displayName,
        web_url: s.webUrl,
      })),
  }),
  defineTool({
    name: 'site_by_url',
    description: 'Get a SharePoint site from its address parts, e.g. hostname "contoso.sharepoint.com" and path "/sites/Marketing".',
    group: 'sharepoint_read',
    shape: { hostname: z.string().min(1), path: z.string().min(1).describe('Starts with /sites/ or /teams/.') },
    handler: async (a, ctx) => {
      const p = a.path.startsWith('/') ? a.path : `/${a.path}`;
      const s = await graph(authFor(ctx, 'sharepoint_read'), 'GET', `/sites/${seg(a.hostname)}:${p.split('/').map(seg).join('/')}`);
      return { id: s.id, name: s.displayName, web_url: s.webUrl };
    },
  }),
  defineTool({
    name: 'site_drives',
    description: 'List a site\'s document libraries (each is a "drive" for the file tools).',
    group: 'sharepoint_read',
    shape: { site_id: site },
    handler: async (a, ctx) =>
      (await graph(authFor(ctx, 'sharepoint_read'), 'GET', `/sites/${siteId(a.site_id)}/drives`, { query: { $select: 'id,name,webUrl,driveType' } })).value,
  }),
  defineTool({
    name: 'lists_list',
    description: 'List a site\'s SharePoint lists and libraries.',
    group: 'sharepoint_read',
    shape: { site_id: site },
    handler: async (a, ctx) =>
      (await graph(authFor(ctx, 'sharepoint_read'), 'GET', `/sites/${siteId(a.site_id)}/lists`, { query: { $select: 'id,displayName,description,webUrl,list' } })).value,
  }),
  defineTool({
    name: 'list_columns',
    description:
      'Show a list\'s columns: each one\'s id, name, type, whether it is required, indexed, unique or read-only, and the choices of a choice column.',
    group: 'sharepoint_read',
    shape: { site_id: site, list_id: list },
    handler: async (a, ctx) =>
      (await graph(authFor(ctx, 'sharepoint_read'), 'GET', `/sites/${siteId(a.site_id)}/lists/${seg(a.list_id)}/columns`)).value
        .filter((c: any) => !c.hidden)
        .map(tidyColumn),
  }),
  defineTool({
    name: 'list_items',
    description:
      'Read items from a SharePoint list, with their column values. Filter with an OData expression on columns, e.g. fields/Status eq \'Draft\'. Filtering works best on indexed columns.',
    group: 'sharepoint_read',
    shape: {
      site_id: site,
      list_id: list,
      columns: z.array(z.string()).optional().describe('Only these columns (their names from list_columns). Default: all.'),
      filter: z.string().optional(),
      allow_non_indexed_filter: z.boolean().optional().describe('Let the filter use columns that are not indexed. Can be slow or fail on large lists.'),
      max_items: z.number().int().min(1).max(500).default(50).describe('Stop after this many items (pages are followed).'),
    },
    handler: async (a, ctx) => {
      const expand = a.columns?.length ? `fields(select=${a.columns.join(',')})` : 'fields';
      const r = await graphAll(
        authFor(ctx, 'sharepoint_read'),
        `/sites/${siteId(a.site_id)}/lists/${seg(a.list_id)}/items`,
        {
          query: { $expand: expand, $filter: a.filter, $top: Math.min(a.max_items, 200) },
          // Known from use of the SharePoint API; not in the Graph reference pages.
          headers: a.allow_non_indexed_filter ? { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' } : undefined,
        },
        a.max_items,
      );
      return { items: r.value.map(tidy), more_available: r.more };
    },
  }),
  defineTool({
    name: 'list_item_create',
    description: 'Add an item to a SharePoint list.',
    group: 'sharepoint_write',
    write: true,
    shape: { site_id: site, list_id: list, fields },
    handler: async (a, ctx) =>
      tidy(await graph(authFor(ctx, 'sharepoint_write'), 'POST', `/sites/${siteId(a.site_id)}/lists/${seg(a.list_id)}/items`, { body: { fields: a.fields } })),
  }),
  defineTool({
    name: 'list_item_update',
    description: 'Change some column values of an item in a SharePoint list. Only the columns you give change.',
    group: 'sharepoint_write',
    write: true,
    shape: { site_id: site, list_id: list, item_id: z.string().min(1), fields },
    handler: async (a, ctx) =>
      graph(authFor(ctx, 'sharepoint_write'), 'PATCH', `/sites/${siteId(a.site_id)}/lists/${seg(a.list_id)}/items/${seg(a.item_id)}/fields`, { body: a.fields }),
  }),

  // ---- List structure: create lists, add and change columns (nothing is deleted) ----
  defineTool({
    name: 'list_create',
    description:
      'Create a SharePoint list on a site, optionally with columns. Every list also gets a Title column. Each column has an internal name (fixed) and a display name.',
    group: 'sharepoint_manage',
    write: true,
    shape: {
      site_id: site,
      display_name: z.string().min(1).describe('The list\'s name.'),
      description: z.string().optional(),
      columns: z.array(columnSpec).max(50).optional(),
    },
    preview: async (a) => ({ site_id: a.site_id, list: newList(a) }),
    handler: async (a, ctx) => {
      const r = await graph(authFor(ctx, 'sharepoint_manage'), 'POST', `/sites/${siteId(a.site_id)}/lists`, { body: newList(a) });
      return { id: r.id, name: r.displayName, web_url: r.webUrl, columns: (r.columns ?? []).filter((c: any) => !c.hidden).map(tidyColumn) };
    },
  }),
  defineTool({
    name: 'list_column_create',
    description: 'Add a column to a SharePoint list.',
    group: 'sharepoint_manage',
    write: true,
    shape: { site_id: site, list_id: list, ...columnShape },
    preview: async (a) => {
      const { site_id, list_id, ...spec } = a;
      return { site_id, list_id, column: columnDefinition(spec) };
    },
    handler: async (a, ctx) => {
      const { site_id, list_id, ...spec } = a;
      return tidyColumn(
        await graph(authFor(ctx, 'sharepoint_manage'), 'POST', `/sites/${siteId(site_id)}/lists/${seg(list_id)}/columns`, { body: columnDefinition(spec) }),
      );
    },
  }),
  defineTool({
    name: 'list_column_update',
    description:
      'Change a column of a SharePoint list: its display name, description, whether it is required, indexed, unique or hidden, or a choice column\'s choices. Its internal name and type can\'t change.',
    group: 'sharepoint_manage',
    write: true,
    shape: columnUpdateShape,
    preview: async (a) => ({
      site_id: a.site_id,
      list_id: a.list_id,
      column_id: a.column_id,
      changes: columnChanges(a as ColumnUpdate),
      choices: a.choices,
      allow_other: a.allow_other,
    }),
    handler: async (a, ctx) => {
      const auth = authFor(ctx, 'sharepoint_manage');
      const path = `/sites/${siteId(a.site_id)}/lists/${seg(a.list_id)}/columns/${seg(a.column_id)}`;
      const body = columnChanges(a);
      if (a.choices !== undefined || a.allow_other !== undefined) {
        // The choice settings are one value: start from the column's current ones so nothing else in them is lost.
        const current = await graph(auth, 'GET', path);
        if (!current.choice) throw new Error(`Column ${current.name} is not a choice column, so it has no choices to change.`);
        body.choice = {
          ...current.choice,
          ...(a.choices !== undefined ? { choices: a.choices } : {}),
          ...(a.allow_other !== undefined ? { allowTextEntry: a.allow_other } : {}),
        };
      }
      return tidyColumn(await graph(auth, 'PATCH', path, { body }));
    },
  }),
];
