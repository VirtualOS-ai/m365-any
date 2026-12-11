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
    description: 'Show a list\'s columns: each one\'s name, type, whether it is required, indexed or read-only, and the choices of a choice column.',
    group: 'sharepoint_read',
    shape: { site_id: site, list_id: list },
    handler: async (a, ctx) =>
      (await graph(authFor(ctx, 'sharepoint_read'), 'GET', `/sites/${siteId(a.site_id)}/lists/${seg(a.list_id)}/columns`)).value
        .filter((c: any) => !c.hidden)
        .map((c: any) => ({
          name: c.name,
          display_name: c.displayName,
          type: FACETS.find((f) => c[f]) ?? 'other',
          required: c.required,
          read_only: c.readOnly,
          indexed: c.indexed,
          choices: c.choice?.choices,
        })),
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
];
