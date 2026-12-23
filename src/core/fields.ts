import { dateToSerial } from './dates.js';
import { CellError } from './errors.js';
import { displayText, isTextField } from './display.js';
import type { FieldOptions, FieldType, SelectOption, Table, TableColumn } from './model.js';
import { parseInput } from './parseInput.js';
import { EditError } from './edit.js';
import { formatValue } from './numfmt.js';
import type { Scalar } from './formula/values.js';
import type { Sheet } from './sheet.js';
import { uid } from './workbook.js';
import { dataRange, updateColumn } from './tables.js';
export { isTextField };

export interface FieldInfo { type: FieldType; label: string; group: 'Basic' | 'Choice' | 'Number' | 'Date' | 'Contact' | 'Relation' | 'System'; desc: string; computed?: boolean }
export const FIELD_TYPES: FieldInfo[] = [
  { type: 'text', label: 'Single line text', group: 'Basic', desc: 'Short text' },
  { type: 'longText', label: 'Long text', group: 'Basic', desc: 'Notes over several lines' },
  { type: 'attachment', label: 'Attachment', group: 'Basic', desc: 'Images, documents and other files' },
  { type: 'checkbox', label: 'Checkbox', group: 'Basic', desc: 'On or off' },
  { type: 'singleSelect', label: 'Single select', group: 'Choice', desc: 'One option from a list' },
  { type: 'multiSelect', label: 'Multiple select', group: 'Choice', desc: 'Several options from a list' },
  { type: 'user', label: 'User', group: 'Choice', desc: 'People in this workbook' },
  { type: 'rating', label: 'Rating', group: 'Choice', desc: 'Stars, hearts or flags' },
  { type: 'number', label: 'Number', group: 'Number', desc: 'Whole or decimal number' },
  { type: 'currency', label: 'Currency', group: 'Number', desc: 'Amount of money' },
  { type: 'percent', label: 'Percent', group: 'Number', desc: 'Fraction shown as a percentage' },
  { type: 'progress', label: 'Progress', group: 'Number', desc: 'Percentage shown as a bar' },
  { type: 'duration', label: 'Duration', group: 'Number', desc: 'Hours, minutes and seconds' },
  { type: 'date', label: 'Date', group: 'Date', desc: 'Calendar date' },
  { type: 'datetime', label: 'Date and time', group: 'Date', desc: 'Calendar date with a time' },
  { type: 'url', label: 'URL', group: 'Contact', desc: 'Web link' },
  { type: 'email', label: 'Email', group: 'Contact', desc: 'Email address' },
  { type: 'phone', label: 'Phone number', group: 'Contact', desc: 'Telephone number' },
  { type: 'barcode', label: 'Barcode', group: 'Contact', desc: 'Code shown as a scannable barcode' },
  { type: 'link', label: 'Link to another table', group: 'Relation', desc: 'Connect records between tables' },
  { type: 'lookup', label: 'Lookup', group: 'Relation', desc: 'Show a column from linked records', computed: true },
  { type: 'rollup', label: 'Rollup', group: 'Relation', desc: 'Summarise linked records', computed: true },
  { type: 'count', label: 'Count', group: 'Relation', desc: 'Number of linked records', computed: true },
  { type: 'formula', label: 'Formula', group: 'Relation', desc: 'Calculated from other columns', computed: true },
  { type: 'button', label: 'Button', group: 'System', desc: 'Opens a link or runs an action', computed: true },
  { type: 'autoNumber', label: 'Autonumber', group: 'System', desc: 'Unique number for each record', computed: true },
  { type: 'createdTime', label: 'Created time', group: 'System', desc: 'When the record was added', computed: true },
  { type: 'modifiedTime', label: 'Last modified time', group: 'System', desc: 'When the record last changed', computed: true },
  { type: 'createdBy', label: 'Created by', group: 'System', desc: 'Who added the record', computed: true },
  { type: 'modifiedBy', label: 'Last modified by', group: 'System', desc: 'Who last changed the record', computed: true },
];
export const fieldInfo = (t: FieldType | undefined) => FIELD_TYPES.find((f) => f.type === t);
/** Types whose values the user cannot type over. `formula` stays editable, as calculated columns are in Excel. */
export const isReadOnlyField = (t: FieldType | undefined) => !!t && t !== 'formula' && !!fieldInfo(t)?.computed;

export const OPTION_COLORS = ['#cfe2ff', '#d1f0d9', '#ffe5b4', '#ffd6d6', '#e6d9fb', '#c9f0ef', '#ffd9ec', '#ece6d6', '#dfe3e8', '#fff3b0'];
export const newOption = (name: string, i: number): SelectOption => ({ id: uid(), name, color: OPTION_COLORS[i % OPTION_COLORS.length] });
/** Split a multi-value cell into its parts. */
export const splitMulti = (v: Scalar): string[] => (typeof v === 'string' ? v.split(',').map((x) => x.trim()).filter(Boolean) : v === null || v instanceof CellError ? [] : [String(v)]);

/** Names linked records can have, lower case. */
function linkKeys(s: Sheet, col: TableColumn): Set<string> | null {
  const t = col.options?.table ? s.wb.tableByName(col.options.table) : null;
  return t && s.wb.cached(`linkkeys|${s.wb.version}|${t.id}`, () => { const o = new Set<string>(), d = dataRange(t); for (let r = d.r1; r <= d.r2; r++) { const n = displayText(t.sheet, r, d.c1).trim().toLowerCase(); if (n) o.add(n); } return o; });
}
/** Split a link cell into record names. Names may contain commas: the longest run that names a record wins. */
export function splitLinks(s: Sheet, col: TableColumn, v: Scalar, also?: string): string[] {
  const p = splitMulti(v); if (p.length < 2) return p;
  const keys = linkKeys(s, col), extra = also?.toLowerCase(), out: string[] = [];
  for (let i = 0; i < p.length; i++) { let j = p.length; for (; j > i + 1; j--) { const k = p.slice(i, j).join(', ').toLowerCase(); if (keys?.has(k) || k === extra) break; } out.push(p.slice(i, j).join(', ')); i = j - 1; }
  return out;
}
export interface LinkPart { name: string; /** Row of the record in the linked table, or -1. */ row: number }
/** Table a link field points to. */
export const linkTarget = (s: Sheet, col: TableColumn) => (col.options?.table ? s.wb.tableByName(col.options.table) : undefined);
export type LinkIndex = { names: Map<string, number>; ids: Map<string, number> };
export const targetIndex = (t: NonNullable<ReturnType<typeof linkTarget>>) => {
  const d = dataRange(t), names = new Map<string, number>(), ids = new Map<string, number>(); for (let r = d.r1; r <= d.r2; r++) { const n = displayText(t.sheet, r, d.c1).trim().toLowerCase(), id = t.sheet.cell(r, d.c1)?.x?.rid; if (n && !names.has(n)) names.set(n, r); if (id && !ids.has(id)) ids.set(id, r); } return { names, ids };
};
/** The records a link cell points to. A link made by choosing a record follows that record, also when others have the same name. */
export function linksOf(s: Sheet, col: TableColumn, r: number, c: number, live: boolean | LinkIndex = false): LinkPart[] {
  const t = linkTarget(s, col), p = splitLinks(s, col, s.value(r, c)); if (!t || !p.length) return p.map((name) => ({ name, row: -1 }));
  const ix = typeof live === 'object' ? live : live ? targetIndex(t) : s.wb.cached(`linkix|${s.wb.version}|${t.id}`, () => targetIndex(t)), l = s.cell(r, c)?.x?.links, ids = l?.length === p.length ? l : null; return p.map((name, i) => ({ name, row: (ids?.[i] ? ix.ids.get(ids[i]!) : undefined) ?? ix.names.get(name.toLowerCase()) ?? -1 }));
}
/** What a picker works with: one key per record, also when names repeat. */
export const linkKey = (row: number, name: string) => `\u0001${row}\u0001${name}`;
export const linkName = (key: string) => (key[0] === '\u0001' ? key.slice(key.indexOf('\u0001', 1) + 1) : key);
/** Link a cell to records, given as keys from `linkKey` or as names. */
export function setLinks(s: Sheet, col: TableColumn, r: number, c: number, keys: string[]) {
  const t = linkTarget(s, col);
  s.wb.transact('Link Records', () => {
    const ids = keys.map((k) => { const m = /^\u0001(\d+)\u0001/.exec(k); if (!m || !t || displayText(t.sheet, +m[1], t.ref.c1).trim() !== linkName(k).trim()) return null; return recordId(t.sheet, +m[1], t.ref.c1); });
    const st = s.styleId(r, c), old = s.cell(r, c)?.x, x = { ...old }; delete x.files; delete x.rich; if (ids.some(Boolean)) x.links = ids; else delete x.links;
    s.wb.putCell(s, r, c, { v: keys.length ? keys.map(linkName).join(', ') : null, s: st, ...(Object.keys(x).length ? { x } : {}) });
  });
}
export function recordId(s: Sheet, r: number, c: number): string { const x = s.cell(r, c); if (x?.x?.rid) return x.x.rid; const rid = uid(); s.wb.putCell(s, r, c, { v: x?.p ? null : x?.v ?? null, ...(x?.f ? { f: x.f } : {}), s: x?.s ?? s.styleId(r, c), x: { ...x?.x, rid } }); return rid; }
/** Parts of a cell that can hold several values. */
export const partsOf = (s: Sheet, col: TableColumn, v: Scalar) => (col.type === 'link' ? splitLinks(s, col, v) : col.type === 'singleSelect' ? (v === null || v === '' ? [] : [String(v)]) : splitMulti(v));

/** Convert typed text for a typed column. `undefined` = no special handling. */
export function coerceField(s: Sheet, col: TableColumn, text: string): Scalar | undefined {
  const t = isTextField(col.type) ? text.trim() : text.trim().replace(/^'/, ''), o = col.options ?? {}, wb = s.wb;
  if (isReadOnlyField(col.type)) throw new EditError(`"${col.name}" is a computed column and can't be edited.`);
  if (t === '') return col.type === 'checkbox' ? false : null;
  const num = (x: string) => { const v = parseInput(x, wb.locale).v; return typeof v === 'number' ? v : null; };
  const need = (n: number | null, what: string) => { if (n === null) throw new EditError(`"${col.name}" needs ${what}.`); return n; };
  switch (col.type) {
    case 'text': case 'longText': case 'phone': case 'email': case 'url': case 'barcode': return text;
    case 'checkbox': return /^(true|yes|y|x|1|on|checked|✓|✔)$/i.test(t);
    case 'rating': { const n = num(t); return n === null ? null : Math.max(0, Math.min(o.max ?? 5, Math.round(n))) || null; }
    case 'number': case 'currency': return need(num(t.replace(new RegExp(`^${(o.symbol ?? '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*`), '')), 'a number');
    case 'percent': { const n = need(num(t), 'a percentage'); return t.includes('%') ? n : +(n / 100).toPrecision(15); }
    case 'progress': { const n = need(num(t), 'a percentage'); return Math.max(0, Math.min(1, t.includes('%') || /^0?[.,]\d/.test(t) ? n : n / 100)); }
    case 'date': case 'datetime': { const d = /^(today|now)$/i.exec(t); if (d) return /now/i.test(t) && col.type === 'datetime' ? nowSerial() : Math.floor(nowSerial()); return need(num(t), 'a date, such as ' + formatValue(Math.floor(nowSerial()), 'm/d/yyyy', wb.locale).text); }
    case 'duration': {
      const m = /^(\d+):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?$/.exec(t);
      if (m) return (+m[1] * 3600 + +m[2] * 60 + +(m[3] ?? 0)) / 86400;
      const u = /^(?:(\d+(?:\.\d+)?)\s*h(?:ours?|rs?)?)?\s*(?:(\d+(?:\.\d+)?)\s*m(?:in(?:utes?)?)?)?\s*(?:(\d+(?:\.\d+)?)\s*s(?:ec(?:onds?)?)?)?$/i.exec(t);
      if (u && (u[1] || u[2] || u[3])) return (+(u[1] ?? 0) * 3600 + +(u[2] ?? 0) * 60 + +(u[3] ?? 0)) / 86400;
      return need(num(t), 'a duration, such as 1:30') / 24;
    }
    case 'singleSelect': return ensureOptions(s, col, [t])[0];
    case 'multiSelect': return ensureOptions(s, col, [...new Set(splitMulti(t))]).join(', ');
    case 'user': return [...new Set(splitMulti(t))].join(', ');
    case 'link': return [...new Set(splitLinks(s, col, t))].join(', ');
    case 'attachment': return undefined;
    default: return undefined;
  }
}
/** Match names to existing options case-insensitively, creating any that are missing. */
export function ensureOptions(s: Sheet, col: TableColumn, names: string[]): string[] {
  const opts = [...(col.options?.options ?? [])];
  let added = false;
  const out = names.map((n) => {
    const hit = opts.find((o) => o.name.toLowerCase() === n.toLowerCase());
    if (hit) return hit.name;
    opts.push(newOption(n, opts.length)); added = true;
    return n;
  });
  if (added) { const t = s.meta.tables.find((x) => x.columns.some((c) => c.id === col.id)); if (t) updateColumn(s, t.id, col.id, { options: { ...col.options, options: opts } }); }
  return out;
}
/** Formula (without `=`) implementing a relational field, relative to the row. */
export function relationFormula(t: Table, type: FieldType, o: FieldOptions): string | null {
  const link = t.columns.find((c) => c.name === o.linkColumn || c.id === o.linkColumn), target = link?.options?.table;
  if (!link || !target) return null;
  const esc = (n: string) => n.replace(/[[\]#'@]/g, "'$&");
  const src = `[@[${esc(link.name)}]]`;
  const key = `INDEX(${target}[],0,1)`;
  if (type === 'count') return `IF(${src}="",0,LINKLOOKUP(${src},${key},${key},"COUNTA"))`;
  const col = `${target}[${esc(o.targetColumn ?? '')}]`;
  if (!o.targetColumn) return null;
  return type === 'lookup' ? `IF(${src}="","",LINKLOOKUP(${src},${key},${col}))` : `LINKLOOKUP(${src},${key},${col},"${o.rollup ?? 'SUM'}")`;
}
export const nowSerial = () => dateToSerial(new Date());
