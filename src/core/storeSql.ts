import type { CellRecord, PartRecord, Store, StoreChange, StoreState } from './store.js';

export interface SqlStatement { sql: string; params: unknown[] }
export interface SqlOptions {
  dialect: 'postgres' | 'sqlite';
  /** Run the statements in one transaction, in order, and return the rows of each. */ run(list: SqlStatement[]): unknown[][] | Promise<unknown[][]>;
  /** Start of the table names; `sheet_` by default. */ prefix?: string;
  /** Create the tables when they are missing; on by default. Turn it off to run `sqlSchema` in a migration of your own. */ setup?: boolean;
}
const prefixOf = (p = 'sheet_', dots = false) => { if (!/^([a-z_][a-z0-9_]{0,40}\.)?[a-z_][a-z0-9_]{0,40}$/i.test(p) || (!dots && p.includes('.'))) throw new Error('A table prefix can only have letters, digits and underscores.'); return p; };
/** The tables, for a migration. Running it twice does no harm. */
export function sqlSchema(dialect: SqlOptions['dialect'], prefix?: string): string[] {
  const pg = dialect === 'postgres', p = prefixOf(prefix, pg), big = pg ? 'bigint' : 'integer', ix = p.replace(/\W/g, '_'), chr = pg ? 'chr' : 'char';
  return [
    `create table if not exists ${p}docs (doc text primary key, rev ${big} not null, cut ${big} not null default 0, moved ${big} not null default 0, outside ${big} not null default 0, tx bigint, seen text not null default '', updated_at ${pg ? 'timestamptz not null default now()' : "text not null default (strftime('%Y-%m-%dT%H:%M:%SZ','now'))"})`,
    `create table if not exists ${p}cells (doc text not null, sheet_id ${big} not null, row_num integer not null, col_num integer not null, address text generated always as ((case when col_num > 702 then ${chr}(65 + (col_num - 703) / 676) else '' end) || (case when col_num > 26 then ${chr}(65 + ((col_num - 27) / 26) % 26) else '' end) || ${chr}(65 + (col_num - 1) % 26) || cast(row_num as text)) ${pg ? 'stored' : 'virtual'}, type text not null default 'text', value text, number ${pg ? "double precision generated always as (case when type = 'number' then cast(value as double precision) end) stored" : "real generated always as (case when type = 'number' then cast(value as real) end) virtual"}, formula text, array_size text, style text, extra text, spilled integer not null default 0, rev ${big} not null default 0, primary key (doc, sheet_id, row_num, col_num))`,
    `create index if not exists ${ix}cells_rev on ${p}cells (doc, rev)`,
    `create table if not exists ${p}parts (doc text not null, key text not null, value text not null, rev ${big} not null, primary key (doc, key))`,
    `create ${pg ? 'or replace view' : 'view if not exists'} ${p}values as select c.doc, ${pg ? "(n.value::json #>> '{}')" : "json_extract(n.value, '$')"} as sheet, c.address, c.row_num, c.col_num, c.type, c.value, c.number, c.formula from ${p}cells c left join ${p}parts n on n.doc = c.doc and n.key = 'sheet:' || c.sheet_id || ':name' where c.type <> 'empty'`,
    // cells that other programs change, which leave `rev` alone, get a revision too, so that open sheets notice. `rev` -1: deleted by a save.
    ...(pg ? [
      `create or replace function ${p}outside() returns trigger language plpgsql as $f$ declare d text := case when tg_op = 'DELETE' then old.doc else new.doc end; n bigint; begin select rev into n from ${p}docs where doc = d and tx = txid_current(); if n is null then update ${p}docs set rev = rev + 1, outside = rev + 1, tx = txid_current() where doc = d returning rev into n; end if; if tg_op = 'DELETE' then update ${p}docs set cut = rev where doc = d and cut < rev; return old; end if; new.rev := coalesce(n, 0); return new; end $f$`,
      ...[['insert', 'new.rev = 0'], ['update', 'new.rev = old.rev'], ['delete', 'old.rev <> -1']].flatMap(([on, when]) => [`drop trigger if exists ${ix}outside_${on} on ${p}cells`, `create trigger ${ix}outside_${on} before ${on} on ${p}cells for each row when (${when}) execute function ${p}outside()`]),
    ] : [['insert', 'new.rev = 0'], ['update of value, type, formula, style, extra', 'new.rev = old.rev']].map(([on, when]) => `create trigger if not exists ${ix}outside_${on.slice(0, 6)} after ${on} on ${p}cells when ${when} begin update ${p}docs set rev = rev + 1, outside = rev + 1 where doc = new.doc; update ${p}cells set rev = coalesce((select rev from ${p}docs where doc = new.doc), 0) where doc = new.doc and sheet_id = new.sheet_id and row_num = new.row_num and col_num = new.col_num; end`).concat(
      `create trigger if not exists ${ix}outside_delete after delete on ${p}cells when old.rev <> -1 begin update ${p}docs set rev = rev + 1, outside = rev + 1, cut = rev + 1 where doc = old.doc; end`)),
  ];
}
/** Text that every database takes: without NUL and halves of characters. */
const clean = (t: string) => (/[\u0000\ud800-\udfff]/.test(t) ? t.replace(/\u0000|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '') : t);
const type = (v: CellRecord['value']) => (v === null ? 'empty' : typeof v === 'object' ? 'error' : typeof v === 'string' ? 'text' : typeof v);
const parse = (t: unknown) => (typeof t === 'string' ? JSON.parse(t) : t);
const row = (c: CellRecord) => { const v = c.value; return [c.sheet, c.row + 1, c.col + 1, type(v), v === null ? null : typeof v === 'object' ? v.error : clean(String(v)), c.formula ? clean(c.formula) : null, c.array ? c.array.join('x') : null, c.style ? JSON.stringify(c.style) : null, c.extra ? JSON.stringify(c.extra) : null, c.spilled ? 1 : 0]; };
function record(q: any): CellRecord {
  const t = q.value, n = t === null ? NaN : Number(t), o: CellRecord = { sheet: Number(q.sheet_id), row: Number(q.row_num) - 1, col: Number(q.col_num) - 1, value: t === null || q.type === 'empty' ? null : q.type === 'number' ? (String(t).trim() && Number.isFinite(n) ? n : String(t)) : q.type === 'boolean' ? /^(true|t|1)$/i.test(String(t)) : q.type === 'error' ? { error: String(t) } : String(t) };
  if (q.formula) o.formula = String(q.formula); if (q.array_size) { const a = String(q.array_size).split('x').map(Number); if (a.length === 2 && a.every((x) => x > 0)) o.array = [a[0], a[1]]; } if (q.style) o.style = parse(q.style); if (q.extra) o.extra = parse(q.extra); if (Number(q.spilled)) o.spilled = true; return o;
}
const CHUNK = 5000, chunks = <T,>(l: T[]) => Array.from({ length: Math.ceil(l.length / CHUNK) }, (_, i) => l.slice(i * CHUNK, (i + 1) * CHUNK));
const COLS = ['sheet_id', 'row_num', 'col_num', 'type', 'value', 'formula', 'array_size', 'style', 'extra', 'spilled'];

/** One document in an SQL database: a row per cell in `sheet_cells`, everything else in `sheet_parts`. Works with any driver that can run statements in a transaction. */
export function sqlStore(doc: string, o: SqlOptions): Store {
  const pg = o.dialect === 'postgres', p = prefixOf(o.prefix, pg), big = pg ? 'bigint' : 'integer', at = (i: number, as?: string) => { const x = pg ? `(j.value ->> ${i})` : `json_extract(j.value, '$[${i}]')`; return as ? `cast(${x} as ${as})` : x; }, each = pg ? 'json_array_elements(cast(? as json)) as j(value)' : 'json_each(?) as j';
  const st = (sql: string, ...params: unknown[]): SqlStatement => { let n = 0; return { sql: pg ? sql.replace(/\?/g, () => '$' + ++n) : sql, params }; };
  let ready: Promise<unknown> | null = null;
  const run = async (list: SqlStatement[]): Promise<any[][]> => {
    try { return (await o.run(list)) as any[][]; } catch (e) {
      if (o.setup === false || !((e as any)?.code === '42P01' || /no such table|relation .* does not exist/i.test(String((e as any)?.message)))) throw e;
      await (ready ??= (async () => { try { await o.run(sqlSchema(o.dialect, p).map((sql) => ({ sql, params: [] }))); } catch (x) { if (!/already exists|duplicate key|concurrently|deadlock/i.test(String((x as any)?.message))) throw x; /* someone else made them at the same moment */ } finally { ready = null; } })()); return (await o.run(list)) as any[][];
    }
  };
  const head = () => st(`select rev, cut, moved, outside, seen from ${p}docs where doc = ?`, doc);
  return {
    async load(since): Promise<StoreState> {
      const from = since && /^\d{1,15}$/.test(since) ? since : '0', rows = `doc = ? and rev > case when cast(? as ${big}) < (select cut from ${p}docs where doc = ?) then 0 else cast(? as ${big}) end`;
      if (from !== '0') { const [h] = await run([head()]); if (h[0] && String(h[0].rev) === from) return { rev: from, full: false, cells: [], parts: [], moved: false }; } // the usual answer to a look for changes
      for (let i = 0; ; i++) {
        const [a, cells, parts, b] = await run([head(), st(`select ${COLS.join(', ')} from ${p}cells where ${rows}`, doc, from, doc, from), st(`select key, value from ${p}parts where ${rows}`, doc, from, doc, from), head()]), h = a[0];
        if (String(h?.rev) !== String(b[0]?.rev) && i < 20) continue; // someone saved between the statements
        if (!h) return { rev: '', full: true, cells: [], parts: [], seen: [] };
        return { rev: String(h.rev), full: from === '0' || Number(from) < Number(h.cut), moved: from === '0' || Number(from) < Number(h.moved), stale: String(h.outside) === String(h.rev), seen: String(h.seen).split(' ').filter(Boolean), cells: cells.map(record), parts: parts.map((q: any): PartRecord => [q.key, parse(q.value)]) };
      }
    },
    async save(d: StoreChange) {
      if (!/^[\w-]{4,64}$/.test(d.id) || !/^\d{0,15}$/.test(d.base)) throw new Error('This change could not be read.'); const cut = d.removed.length + d.removedParts.length > 0 ? 1 : 0, moved = d.moved ? 1 : 0, mine = `exists (select 1 from ${p}docs where doc = ? and seen like ?)`, me = [doc, d.id.replace(/_/g, '\\_') + ' %'], mineX = mine.replace('like ?', "like ? escape '\\'"), now = `(select rev from ${p}docs where doc = ?)`;
      // the first statement claims the next revision; the others do nothing when it didn't get it
      const list = [d.base ? st(`update ${p}docs set rev = rev + 1, cut = case when ${cut} = 1 then rev + 1 else cut end, moved = case when ${moved} = 1 then rev + 1 else moved end, seen = substr(? || seen, 1, 1000), updated_at = ${pg ? 'now()' : "strftime('%Y-%m-%dT%H:%M:%SZ','now')"} where doc = ? and rev = cast(? as ${big})`, d.id + ' ', doc, d.base) : st(`insert into ${p}docs (doc, rev, seen) values (?, 1, ?) on conflict (doc) do nothing`, doc, d.id + ' ')];
      for (const l of chunks(d.removed)) list.push(st(`update ${p}cells set rev = -1 where doc = ? and ${mineX} and exists (select 1 from ${each} where ${at(0, big)} = sheet_id and ${at(1, 'integer')} = row_num and ${at(2, 'integer')} = col_num)`, doc, ...me, JSON.stringify(l.map(([s, r, c]) => [s, r + 1, c + 1]))));
      if (d.removed.length) list.push(st(`delete from ${p}cells where doc = ? and rev = -1`, doc));
      for (const l of chunks(d.removedParts)) list.push(st(`delete from ${p}parts where doc = ? and ${mineX} and key in (select ${pg ? "j.value #>> '{}'" : 'j.value'} from ${each})`, doc, ...me, JSON.stringify(l)));
      for (const l of chunks(d.cells)) list.push(st(`insert into ${p}cells (doc, ${COLS.join(', ')}, rev) select ?, ${COLS.map((c, i) => at(i, i === 0 ? big : i < 3 || c === 'spilled' ? 'integer' : undefined)).join(', ')}, ${now} from ${each} where ${mineX} on conflict (doc, sheet_id, row_num, col_num) do update set ${[...COLS.slice(3), 'rev'].map((c) => `${c} = excluded.${c}`).join(', ')}`, doc, doc, JSON.stringify(l.map(row)), ...me));
      for (const l of chunks(d.parts)) list.push(st(`insert into ${p}parts (doc, key, value, rev) select ?, ${at(0)}, ${at(1)}, ${now} from ${each} where ${mineX} on conflict (doc, key) do update set value = excluded.value, rev = excluded.rev`, doc, doc, JSON.stringify(l.map(([k, v]) => [k, JSON.stringify(v)])), ...me));
      list.push(head()); const h = (await run(list)).at(-1)![0]; return h && String(h.seen).startsWith(d.id + ' ') ? { rev: String(h.rev) } : { conflict: true as const };
    },
  };
}

interface PgClient { query(sql: string, params?: unknown[]): Promise<{ rows: unknown[] }>; release?(e?: unknown): void }
/** Cells in Postgres. `pool` is a `Pool` from `pg` or a compatible driver. */
export function postgresStore(pool: { connect(): Promise<PgClient> }, doc: string, o: Pick<SqlOptions, 'prefix' | 'setup'> = {}): Store {
  return sqlStore(doc, { ...o, dialect: 'postgres', async run(list) {
    const c = await pool.connect(); let bad: unknown;
    try { await c.query('begin'); const out: unknown[][] = []; for (const q of list) out.push((await c.query(q.sql, q.params)).rows); await c.query('commit'); return out; } catch (e) { try { await c.query('rollback'); } catch (x) { bad = x; } throw e; } finally { c.release?.(bad); }
  } });
}
interface SqliteDb { exec(sql: string): unknown; prepare(sql: string): { all(...p: any[]): unknown[]; run(...p: any[]): unknown; reader?: boolean } }
/** Cells in SQLite. `db` comes from `better-sqlite3` or `node:sqlite`. */
export function sqliteStore(db: SqliteDb, doc: string, o: Pick<SqlOptions, 'prefix' | 'setup'> = {}): Store {
  return sqlStore(doc, { ...o, dialect: 'sqlite', run(list) { db.exec('begin immediate'); try { const out = list.map((q) => { const s = db.prepare(q.sql); if (s.reader === false) { s.run(...q.params); return []; } return s.all(...q.params); }); db.exec('commit'); return out; } catch (e) { db.exec('rollback'); throw e; } } });
}
