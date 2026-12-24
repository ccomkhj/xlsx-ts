import { colIndex, colName } from '../address.js';
import { applyRecords, checkStoreChange, fromRecords, recordMap, toRecords, type CellRecord, type PartRecord, type Records, type Store, type StoreChange, type StoreState } from '../store.js';
import type { Workbook } from '../workbook.js';

/*
 * One JSON value per line, without commas between them, so that Git shows an edit as the line it is on and merges edits of different lines:
 *   {"xlsx-ts":1}                            settings of the workbook follow, one per line
 *   {"sheet":1,"name":"Budget"}              starts a sheet; its settings and columns follow
 *   {"column":"A","size":150}
 *   ["Item","Cost"]                          a row of cells; its number is its place
 *   {"row":{"size":40}}                      goes with the row below it
 *   {"skip":100}                             empty rows
 * A cell is a value, "=formula", or an object. Text that starts with = or ' has a ' in front.
 */
const cell = (c: CellRecord, jump: boolean): unknown => {
  const v = c.spilled ? null : c.value, err = v !== null && typeof v === 'object', text = c.formula ?? (typeof v === 'string' && /^[=']/.test(v) ? "'" + v : v);
  if (!c.style && !c.extra && !c.array && !err && !jump) return text;
  return { ...(jump ? { at: colName(c.col) } : {}), ...(err && !c.formula ? { error: (v as { error: string }).error } : text === null ? {} : { v: text }), ...(c.array ? { array: c.array } : {}), ...(c.style ? { style: sorted(c.style) } : {}), ...(c.extra ? { extra: c.extra } : {}) };
};
const sorted = (o: object) => Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined).sort(([a], [b]) => (a < b ? -1 : 1)));
function write(o: Records): string {
  const out: string[] = ['{"xlsx-ts":1}'], line = (v: unknown) => out.push(JSON.stringify(v)), book = [...o.parts].filter(([k]) => k.startsWith('book:') && k !== 'book:sheets' && k !== 'book:active').sort(([a], [b]) => (a < b ? -1 : 1)); for (const [k, v] of book) line({ [k.slice(5)]: v });
  const sheets = new Map<number, CellRecord[]>(); for (const c of o.cells.values()) { if (c.spilled && !c.style && !c.extra) continue; const l = sheets.get(c.sheet); if (l) l.push(c); else sheets.set(c.sheet, [c]); }
  const own = new Map<number, [string, any][]>(); for (const [k, v] of o.parts) { const m = /^sheet:(\d+):(.*)$/.exec(k); if (m) { const l = own.get(+m[1]); if (l) l.push([m[2], v]); else own.set(+m[1], [[m[2], v]]); } }
  for (const id of (o.parts.get('book:sheets') as number[] | undefined) ?? [...sheets.keys()]) {
    const l = own.get(id) ?? [], rows = new Map<number, any>(); line({ sheet: id, name: l.find(([k]) => k === 'name')?.[1] ?? 'Sheet' + id });
    for (const [k, v] of l.filter(([k]) => /^[a-zA-Z]+$/.test(k) && k !== 'name').sort(([a], [b]) => (a < b ? -1 : 1))) line({ [k]: v });
    for (const [k, v] of l.filter(([k]) => k.startsWith('col:')).sort((a, b) => +a[0].slice(4) - +b[0].slice(4))) line({ column: colName(+k.slice(4)), ...v }); for (const [k, v] of l) if (k.startsWith('row:')) rows.set(+k.slice(4), v);
    const cells = new Map<number, CellRecord[]>(); for (const c of sheets.get(id) ?? []) { const q = cells.get(c.row); if (q) q.push(c); else cells.set(c.row, [c]); }
    let next = 0; for (const r of [...new Set([...cells.keys(), ...rows.keys()])].sort((a, b) => a - b)) {
      if (r - next > 3) line({ skip: r - next }); else for (; next < r; next++) line([]); next = r + 1; if (rows.has(r)) line({ row: rows.get(r) });
      const a: unknown[] = []; let n = 0; for (const c of (cells.get(r) ?? []).sort((x, y) => x.col - y.col)) { const jump = c.col - n > 8; if (!jump) for (; n < c.col; n++) a.push(null); a.push(cell(c, jump)); n = c.col + 1; } line(a);
    }
  }
  return out.join('\n') + '\n';
}
function read(text: string): Records {
  const cells: CellRecord[] = [], parts: PartRecord[] = [], ids: number[] = []; let id = 0, r = 0, dim: any = null;
  text.split(/\r?\n/).forEach((t, i) => {
    if (!t.trim()) return; const bad = (m: string) => new Error(`Line ${i + 1}: ${m}`); if (/^(<{7}|={7}|>{7})/.test(t)) throw bad('there is a Git conflict to resolve first.'); let v: any; try { v = JSON.parse(t); } catch { throw bad('this is not a line of a sheet.'); }
    if (Array.isArray(v)) {
      if (!id) throw bad('a row of cells before the first sheet.'); if (dim) { parts.push([`sheet:${id}:row:${r}`, dim]); dim = null; } let c = 0;
      for (const x of v) { const o: any = x !== null && typeof x === 'object' ? x : { v: x }; if (typeof o.at === 'string') { const k = colIndex(o.at); if (!(k >= c)) throw bad(`there is no column ${o.at} here.`); c = k; } const q = o.v ?? null, f = typeof q === 'string' && q.length > 1 && q[0] === '=';
        const n: CellRecord = { sheet: id, row: r, col: c++, value: o.error ? { error: o.error } : f ? null : typeof q === 'string' && q[0] === "'" ? q.slice(1) : q }; if (f) n.formula = q; if (o.array) n.array = o.array; if (o.style) n.style = o.style; if (o.extra) n.extra = o.extra; if (n.value !== null || f || n.style || n.extra) cells.push(n); }
      r++; return;
    }
    if (!v || typeof v !== 'object') throw bad('this is not a line of a sheet.');
    if ('xlsx-ts' in v) { if (v['xlsx-ts'] !== 1) throw bad('this was written by a newer version.'); return; }
    if ('sheet' in v) { id = v.sheet; if (!Number.isSafeInteger(id) || id < 1 || ids.includes(id)) throw bad('a sheet needs a number of its own.'); ids.push(id); parts.push([`sheet:${id}:name`, String(v.name ?? 'Sheet' + id)]); r = 0; dim = null; return; }
    if (id && 'column' in v) { const { column, ...d } = v; parts.push([`sheet:${id}:col:${colIndex(String(column))}`, d]); return; } if (id && 'row' in v) { dim = v.row; return; } if (id && 'skip' in v) { r += Number(v.skip) || 0; return; }
    for (const [k, x] of Object.entries(v)) parts.push([id ? `sheet:${id}:${k}` : `book:${k}`, x]);
  });
  if (ids.length) parts.unshift(['book:sheets', ids]); const ok = checkStoreChange({ id: 'text', base: '', cells, parts, removed: [], removedParts: [] }); if (!ok) throw new Error('This is not a sheet, or a value in it is out of range.'); return recordMap(ok);
}

/** A workbook as text for a Git repository: a line per row of cells, so that changes can be read, reviewed and merged. Results of formulas are left out. */
export const toText = (wb: Workbook): string => write(recordMap(toRecords(wb)));
/** The workbook written by `toText`. Formulas are calculated. */
export const fromText = (text: string): Workbook => { const o = read(text); return fromRecords({ cells: o.cells.values(), parts: o.parts }); };

const hash = (t: string) => { let a = 0xdeadbeef, b = 0x41c6ce57; for (let i = 0; i < t.length; i++) { const c = t.charCodeAt(i); a = Math.imul(a ^ c, 2654435761); b = Math.imul(b ^ c, 1597334677); } a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909); b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909); return ((b >>> 0) * 4096 + (a >>> 20)).toString(36); };
/** A store that is one text file, e.g. in the repository of the app: `textStore({ read: () => readFile(path, 'utf8').catch(() => ''), write: (t) => writeFile(path, t) })`. */
export function textStore(file: { read(): string | Promise<string>; write(text: string): unknown }): Store {
  const seen: string[] = []; let work: Promise<unknown> = Promise.resolve(); const alone = <T,>(f: () => Promise<T>): Promise<T> => { const p = work.then(f, f); work = p.catch(() => {}); return p; };
  return {
    load: (since) => alone(async (): Promise<StoreState> => { const t = await file.read(), rev = t.trim() ? hash(t) : ''; if (since && rev === since) return { rev, full: false, cells: [], parts: [], moved: false }; const o = t.trim() ? read(t) : recordMap({ cells: [], parts: [] }); return { rev, full: true, cells: [...o.cells.values()], parts: [...o.parts], seen: [...seen] }; }),
    save: (d: StoreChange) => alone(async () => { const t = await file.read(), rev = t.trim() ? hash(t) : ''; if (seen[0] === d.id) return { rev }; if (rev !== d.base) return { conflict: true as const }; const o = t.trim() ? read(t) : recordMap({ cells: [], parts: [] }); applyRecords(o, d); const n = write(o); if (n !== t) await file.write(n); seen.unshift(d.id); seen.length = Math.min(seen.length, 30); return { rev: hash(n) }; }),
  };
}
