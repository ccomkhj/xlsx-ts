import { execFile } from 'node:child_process';
import { mkdirSync } from 'node:fs';
import { readFile, writeFile } from 'node:fs/promises';
import type { IncomingMessage, ServerResponse } from 'node:http';
import { resolve } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { sqliteStore, storeHandler, textStore } from '../../src/core/index';

const dir = resolve('examples/database/data'), file = resolve(dir, 'rota.sheet'); mkdirSync(dir, { recursive: true });
const db = new DatabaseSync(process.env.SHEETS_DB ?? resolve(dir, 'sheets.db'));

// ---- this is all an app needs. In Next.js, `export const { GET, POST } = storeHandler(…)` in app/api/sheets/[id]/route.ts
const cells = storeHandler(() => sqliteStore(db, 'budget'));
const text = textStore({ read: () => readFile(file, 'utf8').catch(() => ''), write: (t) => writeFile(file, t) }), git = storeHandler(() => text);

// ---- the rest shows what is stored
export const QUERIES = ["update sheet_cells set value = '12' where address = 'B3' and doc = 'budget'", "update sheet_cells set value = round(number * 1.1, 2) where address like 'C%' and type = 'number' and formula is null and doc = 'budget'", "select address, number from sheet_values where doc = 'budget' and number > 500"];
const say = (v: unknown) => new Response(JSON.stringify(v), { headers: { 'content-type': 'application/json' } });
const diff = () => new Promise<string>((ok) => execFile('git', ['diff', '-U0', '--no-color', '--', file], (_, out) => ok(out ?? '')));
async function answer(req: Request): Promise<Response | null> {
  const path = new URL(req.url).pathname, post = req.method === 'POST';
  if (path === '/api/sheets/budget') return post ? cells.POST(req, null) : cells.GET(req, null);
  if (path === '/api/sheets/rota') return post ? git.POST(req, null) : git.GET(req, null);
  if (path === '/api/rows') { try { return say(db.prepare("select address, type, value, formula, rev from sheet_cells where doc = 'budget' and type <> 'empty' order by row_num, col_num limit 200").all()); } catch { return say([]); } }
  if (path === '/api/file') return say({ text: await readFile(file, 'utf8').catch(() => ''), diff: await diff() });
  if (path === '/api/query' && post && req.headers.get('content-type') === 'application/json') { const q = QUERIES[Number(await req.json())]; if (q) return say(/^select/.test(q) ? db.prepare(q).all() : [db.prepare(q).run()].map((r) => ({ changed: Number(r.changes) }))); }
  return null;
}
/** Middleware for Node's own requests, which Vite uses. */
export async function api(q: IncomingMessage, s: ServerResponse, next: (e?: unknown) => void) {
  if (!q.url?.startsWith('/api/')) return next();
  try {
    const parts: Buffer[] = []; if (q.method === 'POST') for await (const p of q) parts.push(p as Buffer);
    const r = await answer(new Request('http://127.0.0.1' + q.url, { method: q.method, headers: { 'content-type': q.headers['content-type'] ?? '' }, body: q.method === 'POST' ? Buffer.concat(parts) : undefined })); if (!r) return next();
    s.writeHead(r.status, Object.fromEntries(r.headers)); s.end(await r.text());
  } catch (e) { next(e); }
}
