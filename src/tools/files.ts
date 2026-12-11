import fs from 'node:fs';
import path from 'node:path';
import mammoth from 'mammoth';
import { extractText, getDocumentProxy } from 'unpdf';
import { z } from 'zod';
import { defineTool, ToolDef, authFor } from '../tool.js';
import { graph, graphBytes, Ctx } from '../http.js';
import { DOWNLOAD_DIR } from '../config.js';
import type { GroupName } from '../scopes.js';
import { siteId } from './sharepoint.js';

const MAX_READ_BYTES = 25 * 1024 * 1024;
const MAX_DOWNLOAD_BYTES = 100 * 1024 * 1024;
const TEXT_EXT = new Set(['.txt', '.md', '.csv', '.tsv', '.json', '.xml', '.html', '.htm', '.vtt', '.srt', '.log', '.yml', '.yaml', '.ini', '.rtf']);

/** Where a file or folder is: a document library (drive_id) or a site's default library (site_id), then an item id or a path. */
const where = {
  drive_id: z.string().optional().describe('A document library id from site_drives.'),
  site_id: z.string().optional().describe('Or a site id: its default document library is used.'),
  item_id: z.string().optional().describe('A file or folder id from drive_children.'),
  path: z.string().optional().describe('Or a path inside the library, like "Campaigns/Q4/brief.docx". Leave out both for the library\'s top level.'),
};
/** Where a file or folder is in your own OneDrive: an item id or a path. */
const mine = {
  item_id: z.string().optional().describe('A file or folder id from onedrive_children.'),
  path: z.string().optional().describe('Or a path in your OneDrive, like "Documents/notes.docx". Leave out both for the top level.'),
};
/** `mine`: your own OneDrive (/me/drive), for work and personal accounts alike. */
type Where = { mine?: boolean; drive_id?: string; site_id?: string; item_id?: string; path?: string };

function itemPath(a: Where, suffix = ''): string {
  const base = a.mine
    ? '/me/drive'
    : a.drive_id
      ? `/drives/${encodeURIComponent(a.drive_id)}`
      : a.site_id
        ? `/sites/${siteId(a.site_id)}/drive`
        : (() => {
            throw new Error('Give drive_id (from site_drives) or site_id.');
          })();
  if (a.item_id) return `${base}/items/${encodeURIComponent(a.item_id)}${suffix}`;
  if (a.path) {
    const p = a.path.replace(/^\/+|\/+$/g, '').split('/').map(encodeURIComponent).join('/');
    return `${base}/root:/${p}${suffix ? `:${suffix}` : ''}`;
  }
  return `${base}/root${suffix}`;
}

const safeName = (n: string) => n.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_').slice(0, 150) || 'file';

async function meta(ctx: Ctx, group: GroupName, a: Where) {
  return graph(authFor(ctx, group), 'GET', itemPath(a), { query: { $select: 'id,name,size,file,folder,webUrl,lastModifiedDateTime' } });
}

async function children(ctx: Ctx, group: GroupName, a: Where, top: number) {
  return (
    await graph(authFor(ctx, group), 'GET', itemPath(a, '/children'), {
      query: { $top: top, $select: 'id,name,size,folder,file,webUrl,lastModifiedDateTime' },
    })
  ).value.map((i: any) => ({
    id: i.id,
    name: i.name,
    kind: i.folder ? 'folder' : 'file',
    size: i.size,
    modified: i.lastModifiedDateTime,
    web_url: i.webUrl,
  }));
}

async function readText(ctx: Ctx, group: GroupName, a: Where, maxChars: number, listTool: string) {
  const m = await meta(ctx, group, a);
  if (m.folder) throw new Error(`${m.name} is a folder: use ${listTool}.`);
  if (m.size > MAX_READ_BYTES) throw new Error(`${m.name} is ${Math.round(m.size / 1e6)} MB, too big to read here (limit ${MAX_READ_BYTES / 1e6} MB). Download it instead.`);
  const { bytes } = await graphBytes(authFor(ctx, group), itemPath({ ...a, item_id: m.id, path: undefined }, '/content'));
  const ext = path.extname(m.name).toLowerCase();
  let text: string;
  if (ext === '.docx') text = (await mammoth.extractRawText({ buffer: Buffer.from(bytes) })).value;
  else if (ext === '.pdf') text = (await extractText(await getDocumentProxy(bytes), { mergePages: true })).text;
  else if (TEXT_EXT.has(ext)) text = new TextDecoder('utf-8').decode(bytes);
  else throw new Error(`${m.name}: I can't read ${ext || 'this type'} as text. Download it instead.`);
  const cut = text.length > maxChars;
  return { name: m.name, web_url: m.webUrl, modified: m.lastModifiedDateTime, characters: text.length, cut, text: cut ? text.slice(0, maxChars) : text };
}

async function download(ctx: Ctx, group: GroupName, a: Where) {
  const m = await meta(ctx, group, a);
  if (m.folder) throw new Error(`${m.name} is a folder.`);
  if (m.size > MAX_DOWNLOAD_BYTES) throw new Error(`${m.name} is ${Math.round(m.size / 1e6)} MB; the limit is ${MAX_DOWNLOAD_BYTES / 1e6} MB.`);
  const { bytes } = await graphBytes(authFor(ctx, group), itemPath({ ...a, item_id: m.id, path: undefined }, '/content'));
  fs.mkdirSync(DOWNLOAD_DIR, { recursive: true });
  const target = path.join(DOWNLOAD_DIR, `${new Date().toISOString().replace(/[:.]/g, '-')}-${safeName(m.name)}`);
  fs.writeFileSync(target, bytes);
  return { saved_to: target, name: m.name, bytes: bytes.length };
}

const maxChars = z.number().int().min(1000).max(200000).default(100000).describe('Cut the text here.');
const READABLE = 'Works for Word (.docx), PDF, and text-like files (.txt .md .csv .json .xml .html .vtt …). Other types (PowerPoint, Excel, images) can be downloaded instead.';

export const tools: ToolDef[] = [
  // ---- SharePoint document libraries ----
  defineTool({
    name: 'drive_children',
    description: 'List the files and folders in a document library or one of its folders.',
    group: 'sharepoint_read',
    shape: { ...where, top: z.number().int().min(1).max(200).default(100) },
    handler: async (a, ctx) => children(ctx, 'sharepoint_read', a, a.top),
  }),
  defineTool({
    name: 'file_read_text',
    description: `Read a document in a SharePoint library as text. ${READABLE}`,
    group: 'sharepoint_read',
    shape: { ...where, max_chars: maxChars },
    handler: async (a, ctx) => readText(ctx, 'sharepoint_read', a, a.max_chars, 'drive_children'),
  }),
  defineTool({
    name: 'file_download',
    description: 'Save a file from SharePoint to this computer (a folder under the server\'s data folder) and return where it is.',
    group: 'sharepoint_read',
    shape: where,
    handler: async (a, ctx) => download(ctx, 'sharepoint_read', a),
  }),

  // ---- Your own OneDrive (work and personal accounts) ----
  defineTool({
    name: 'onedrive_children',
    description: 'List the files and folders in your own OneDrive, or in one of its folders.',
    group: 'files_read',
    shape: { ...mine, top: z.number().int().min(1).max(200).default(100) },
    handler: async (a, ctx) => children(ctx, 'files_read', { ...a, mine: true }, a.top),
  }),
  defineTool({
    name: 'onedrive_read_text',
    description: `Read a document in your own OneDrive as text. ${READABLE}`,
    group: 'files_read',
    shape: { ...mine, max_chars: maxChars },
    handler: async (a, ctx) => readText(ctx, 'files_read', { ...a, mine: true }, a.max_chars, 'onedrive_children'),
  }),
  defineTool({
    name: 'onedrive_download',
    description: 'Save a file from your own OneDrive to this computer (a folder under the server\'s data folder) and return where it is.',
    group: 'files_read',
    shape: mine,
    handler: async (a, ctx) => download(ctx, 'files_read', { ...a, mine: true }),
  }),
];
