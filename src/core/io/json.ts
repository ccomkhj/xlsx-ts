import { CellError, errorFromCode, ERR, type ErrorCode } from '../errors.js';
import type { Formula } from '../formula/formula.js';
import { CalcState } from '../graph.js';
import { getLocale } from '../locale.js';
import type { Cell, CellExtra, DimInfo, SheetMeta, WorkbookMeta } from '../model.js';
import { defaultMeta } from '../sheet.js';
import { cleanDim, cleanExtra, cleanSetting, cleanStyle } from '../shape.js';
import type { Style } from '../style.js';
import { Workbook } from '../workbook.js';

type JV = string | number | boolean | null | { e: ErrorCode };
/** `null` = no cell; a bare value = unformatted constant; otherwise [value, style, formula index or -1, extras]. */
export type CellJSON = JV | [v: JV, s: number, f?: number, x?: CellExtra];
export interface SheetJSON {
  id: number; /** Sheet settings that differ from a new sheet. `name` is always present. */ meta: Partial<SheetMeta> & { name: string };
  /** Runs of cells: [row, first column, ...cells]. */
  cells: [number, number, ...CellJSON[]][];
  rows?: [number, DimInfo][]; cols?: [number, DimInfo][];
  /** Flat row, column pairs of formulas to calculate on load (arrays that spill, pending changes). */
  due?: number[];
}
/** Versioned, JSON-serialisable snapshot of a workbook. */
export interface WorkbookJSON {
  app: 'xlsx-ts'; v: 1; meta: WorkbookMeta; locale?: [id: string, currency: string];
  /** Styles referenced by cells, rows and columns. Entry 0 is the default style. */
  styles: Style[];
  /** Distinct formulas as text at a host cell (plus the size of a legacy array); cells share entries. */
  formulas: ([text: string, r: number, c: number] | [text: string, r: number, c: number, rows: number, cols: number])[];
  sheets: SheetJSON[];
}

/** Snapshot of the whole workbook. Shares immutable metadata with it: serialise or treat as read-only. */
export function toJSON(wb: Workbook): WorkbookJSON {
  const styles: Style[] = [{}], map: number[] = [0], formulas: WorkbookJSON['formulas'] = [], fx = new Map<Formula, number>();
  const sid = (s: number) => { let k = map[s]; if (k === undefined) { k = map[s] = styles.length; styles.push(wb.styles.get(s)); } return k; };
  const dims = (m: Map<number, DimInfo>): [number, DimInfo][] | undefined => (m.size ? [...m].sort((a, b) => a[0] - b[0]).map(([i, d]) => [i, d.s ? { ...d, s: sid(d.s) } : d]) : undefined);
  const val = (v: Cell['v']): JV => (v instanceof CellError ? { e: v.code } : v);
  const sheets = wb.sheets.map((s): SheetJSON => {
    const cells: SheetJSON['cells'] = [], due: number[] = [];
    for (let r = 0; r < s.rows.length; r++) {
      const row = s.rows[r];
      if (!row) continue;
      let run: SheetJSON['cells'][number] | null = null, gap = 0;
      for (let c = 0; c < row.length; c++) {
        const x = row[c];
        // spilled values are recreated by their formula, with the format of their row or column
        if (!x || (x.p && !x.x && x.s === (s.rowInfo.get(r)?.s ?? s.colInfo.get(c)?.s ?? 0))) { gap++; continue; }
        if (!run || gap > 8) cells.push((run = [r, c])); else for (; gap > 0; gap--) run.push(null);
        gap = 0;
        const v = x.p ? null : val(x.v);
        let f = -1;
        if (x.f) {
          const known = fx.get(x.f);
          if (known !== undefined) f = known;
          else { const t = x.f.text({ r, c, sheetName: wb.sheetNameOf }), cse = x.f.cse; f = formulas.length; fx.set(x.f, f); formulas.push(cse ? [t, r, c, cse.rows, cse.cols] : [t, r, c]); }
          const n = x.node;
          if (n && (n.spill || n.blocked || n.state !== CalcState.Clean)) due.push(r, c);
        }
        run.push(x.x ? [v, sid(x.s), f, x.x] : f >= 0 ? [v, sid(x.s), f] : x.s || v === null ? [v, sid(x.s)] : v);
      }
    }
    const d = defaultMeta(s.name) as unknown as Record<string, unknown>, meta: Record<string, unknown> = { name: s.name };
    for (const [k, v] of Object.entries(s.meta)) if (v !== undefined && JSON.stringify(v) !== JSON.stringify(d[k])) meta[k] = v;
    const out: SheetJSON = { id: s.id, meta: meta as SheetJSON['meta'], cells }, rows = dims(s.rowInfo), cols = dims(s.colInfo);
    if (rows) out.rows = rows;
    if (cols) out.cols = cols;
    if (due.length) out.due = due;
    return out;
  });
  const out: WorkbookJSON = { app: 'xlsx-ts', v: 1, meta: wb.meta, styles, formulas, sheets };
  if (wb.locale.id !== 'en-US') out.locale = [wb.locale.id, wb.locale.currency];
  return out;
}

/** Marks a cell for calculation while other cached values are trusted. */
const DUE = { blocked: true } as unknown as Cell['node'];
/** Rebuild a workbook from a snapshot, into `wb` when given (its content and undo history are replaced). */
export function fromJSON(json: WorkbookJSON, wb: Workbook = new Workbook({ empty: true })): Workbook {
  if (!json || typeof json !== 'object' || json.app !== 'xlsx-ts' || !Array.isArray(json.sheets) || !Array.isArray(json.styles) || !Array.isArray(json.formulas)) throw new Error('Not a workbook snapshot.');
  if (json.v !== 1) throw new Error(`This snapshot was saved by a newer version (format ${json.v}).`);
  wb.load(() => {
    wb.sheets = [];
    if (json.locale) wb.locale = getLocale(json.locale[0], json.locale[1]);
    const sm = json.styles.map((s) => wb.styles.intern(cleanStyle(s))), blank: WorkbookMeta = { names: [], users: [], calc: { mode: 'auto' } }, meta = { ...blank } as WorkbookMeta; // damaged parts are left out
    for (const k of Object.keys(json.meta ?? {}) as (keyof WorkbookMeta)[]) { const v = cleanSetting(true, k, json.meta[k]); if (v !== undefined) (meta as any)[k] = v; }
    for (const k of new Set([...Object.keys(wb.meta), ...Object.keys(meta)]) as Set<keyof WorkbookMeta>) wb.setWb(k, meta[k]);
    // every sheet must exist before formulas are compiled
    const sheets = json.sheets.map((j) => wb.loadSheet(typeof j.meta.name === 'string' && j.meta.name.trim() ? j.meta.name : wb.uniqueSheetName(), Number.isSafeInteger(j.id) && !wb.sheetById(j.id) ? j.id : undefined));
    const fx = json.formulas.map((f) => { try { const x = wb.compile(f[0], f[1], f[2]); return f.length > 3 ? x.withCse({ rows: f[3]!, cols: f[4]! }) : x; } catch { return undefined; } });
    json.sheets.forEach((j, i) => {
      const s = sheets[i], due = new Set<number>();
      for (const k of Object.keys(j.meta) as (keyof SheetMeta)[]) { const v = cleanSetting(false, k, j.meta[k]); if (v !== undefined && k !== 'name') wb.setMeta(s, k, v as never); }
      for (const [r, d0] of j.rows ?? []) { const d = cleanDim(d0); if (d) wb.putDim(s, 'row', r, d.s ? { ...d, s: sm[d.s] ?? 0 } : d); }
      for (const [c, d0] of j.cols ?? []) { const d = cleanDim(d0); if (d) wb.putDim(s, 'col', c, d.s ? { ...d, s: sm[d.s] ?? 0 } : d); }
      for (let k = 0; k < (j.due?.length ?? 0); k += 2) due.add(j.due![k] * 16384 + j.due![k + 1]);
      for (const run of j.cells) {
        const r = run[0];
        for (let k = 2; k < run.length; k++) {
          const e = run[k] as CellJSON, c = run[1] + k - 2;
          if (e === null) continue;
          if (!Array.isArray(e)) { wb.putCell(s, r, c, { v: scalar(e), s: 0 }); continue; }
          const f = e[2] !== undefined && e[2] >= 0 ? fx[e[2]] : undefined, x: Cell = { v: scalar(e[0]), s: sm[e[1]] ?? 0 };
          if (f) { x.f = f; if (due.has(r * 16384 + c)) x.node = DUE; }
          if (e[3]) { const q = cleanExtra(e[3]); if (q) x.x = q; }
          wb.putCell(s, r, c, x);
        }
      }
    });
    if (!wb.sheets.length) wb.loadSheet('Sheet1');
  }, true);
  wb.clearHistory();
  return wb;
}
const scalar = (v: JV): Cell['v'] => (v !== null && typeof v === 'object' ? errorFromCode(v.e) ?? ERR.VALUE : v);
