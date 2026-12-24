import { openPortal } from './portal.js';
import { Component, forwardRef, useEffect, useImperativeHandle, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore, type CSSProperties, type ReactNode, type Ref } from 'react';
import { createPortal } from 'react-dom';
import type { Range } from '../core/address.js';
import type { Scalar } from '../core/formula/values.js';
import { sheetToCsv, type SheetCsvOptions } from '../core/io/csv.js';
import type { Collab } from '../core/collab.js';
import { openStore, type Store, type StoreSession, type StoreStatus } from '../core/store.js';
import { fromJSON, toJSON, type WorkbookJSON } from '../core/io/json.js';
import { readXlsx } from '../core/io/xlsxRead.js';
import { getLocale } from '../core/locale.js';
import { writeXlsx } from '../core/io/xlsxWrite.js';
import type { Attachment, Table, UserInfo } from '../core/model.js';
import { setInput } from '../core/edit.js';
import type { Sheet } from '../core/sheet.js';
import { Workbook, type ChangeEvent, type ChangeSource } from '../core/workbook.js';
import { importWorkbook } from '../core/sheets.js';
import './commands.js';
import { bindRows, type Column, type RowBinding, type RowsChange } from './binding.js';
import { Controller, type ControllerOptions, type MenuState, type RemoteCursor } from './controller.js';
import { Dialogs } from './Dialogs.js';
import './files.js';
import { FormulaBar } from './FormulaBar.js';
import { inkFor, isTheme, skinOf, themeOf, THEMES, type SheetTheme, type ThemeChoice, type ThemeName } from '../core/themes.js';
import { THEME } from '../core/tables.js';
import { paletteOf, skinVars } from './grid/theme.js';
import { comfort, hostLook, hostVars, NO_VARS, watchLook, type HostLook } from './grid/embed.js';
import { Grid } from './Grid.js';
import { viewOf } from './commands.js';
import { Menus } from './Menus.js';
import { Panels } from './Panels.js';
import { Ribbon } from './Ribbon.js';
import { injectCss } from './styles.js';
import { SheetTabs, StatusBar } from './Tabs.js';
import { Btn, Ctx, cx, Icon, useCtl, useUi, type Items } from './ui.js';
import { FileViewer, RecordDialog, ViewArea, ViewBar } from './views/index.js';

export type CellInput = Scalar | Date;
export type SheetInput = { name: string; data: CellInput[][] };
export interface SpreadsheetProps<Row extends object = any> {
  /** Workbook to show. Create it yourself to share it, load a file on the server, or keep it in a store. */
  workbook?: Workbook;
  /** Initial content when no `workbook` is given: saved JSON, xlsx bytes, a 2-D array (text starting with `=` is a formula) or named sheets. */
  defaultValue?: WorkbookJSON | ArrayBuffer | Uint8Array | CellInput[][] | SheetInput[];
  /** Bind an array of records, as in a data grid. Edits, new and deleted rows are reported through `onRowsChange`. */
  rows?: readonly Row[]; columns?: readonly Column<Row>[]; /** Return `false` to refuse the edit; the grid goes back to what it was. */ onRowsChange?: (rows: Row[], change: RowsChange<Row>) => void | false | Promise<void>; /** Stable key for a record. */ getRowId?: (row: Row) => string | number;
  /** Called once the spreadsheet is ready; `ref` is still null in a parent's first effect. */
  onReady?: (sheet: SpreadsheetRef) => void;
  onChange?: (e: ChangeEvent & { workbook: Workbook }) => void;
  onSelectionChange?: (e: { sheet: string; ranges: Range[]; active: { row: number; column: number } }) => void;
  /** Ctrl+S. Without it, Ctrl+S downloads the workbook as xlsx. */
  onSave?: (wb: Workbook) => void;
  /** A file was opened from the File menu. The workbook is swapped in unless you pass `workbook` or `rows` yourself. */
  onOpen?: (wb: Workbook, fileName: string) => void;
  /** Store an attached file and return its URL. Without it, files are embedded as data URLs. */
  uploadFile?: (file: File) => Promise<{ url: string; thumbnail?: string } | string>; maxFileSize?: number;
  /** Pictures that `IMAGE` formulas load from other sites: `true` loads all, `false` none, a function decides per address. By default the user is asked per site. */
  cellImages?: ControllerOptions['cellImages'];
  /** New entries under a list take over its format, its formulas and its totals. On by default. */
  extendLists?: boolean;
  onButton?: ControllerOptions['onButton']; onError?: (message: string) => void;
  /** Name written on comments and created-by fields, and people offered by user fields. */
  user?: string; users?: UserInfo[];
  /** How numbers and dates are typed and shown, e.g. `de-DE`. Without it, the workbook's own setting is used (English for new and opened files). */ locale?: string;
  readOnly?: boolean;
  /** The look: a theme that comes with the spreadsheet (`'lagoon'`, `'manuscript'`, …), one of your own, or only `light`, `dark` or `auto`. A theme that somebody chose in the spreadsheet is saved with it and comes first. */
  theme?: 'light' | 'dark' | 'auto' | ThemeName | SheetTheme;
  /** Which version of the theme: `auto` follows the system. Without it a theme is light, and with `chrome="cells"` as light or dark as the page. */ mode?: 'light' | 'dark' | 'auto';
  /** Themes that people can choose from; all that come with the spreadsheet when left out. `false` leaves the look to you: `theme` always applies. */ themes?: ThemeChoice[] | false; /** Someone chose a theme, or none (`null`). */ onThemeChange?: (t: ThemeChoice | null) => void;
  /** Accent colour as #rrggbb. */ accent?: string;
  /** `full` shows everything, `compact` drops the ribbon, `minimal` shows the grid alone. `cells` shows only the cells, as a part of your page: they take over its font and colours, are as high as their content and as wide as their container, and formatting is on a small bar at the selection. */
  chrome?: 'full' | 'compact' | 'minimal' | 'cells'; /** With `chrome="cells"`: height at which the cells start to scroll. */ maxHeight?: number | string; /** With `chrome="cells"`: `false` leaves out the row numbers and column letters that appear while the cells are in use. */ headings?: boolean; ribbon?: boolean; formulaBar?: boolean; sheetTabs?: boolean; statusBar?: boolean;
  toolbarLeft?: ReactNode; toolbarRight?: ReactNode; menuItems?: (m: MenuState, c: Controller) => Items;
  /** Where the content lives, cell by cell: `httpStore('/api/sheets/budget')` for a database behind a route, or a store of your own. Edits save themselves, changes by others come in, and `defaultValue` fills a store that is still empty. Not together with `workbook`, `rows` or `collab`. */
  store?: Store; /** Whether everything is saved. */ onStoreStatus?: (s: { status: StoreStatus; unsaved: boolean; error: Error | null }) => void;
  /** Real-time editing: a `Collab` or the result of `connectCollab`. Its workbook is shown, with other people's selections. */
  collab?: Collab;
  /** Selections of other people, drawn in the grid. Filled in for you with `collab`. */
  cursors?: RemoteCursor[];
  /** Options for File > Export as CSV, e.g. `{ escapeFormulas: true }` when others open the file in a spreadsheet program. */ csv?: SheetCsvOptions;
  /** For a Content-Security-Policy without 'unsafe-inline' styles: the nonce of the page. A `<meta property="csp-nonce" nonce="…">` works too. */ nonce?: string;
  fileName?: string; autoFocus?: boolean; className?: string; style?: CSSProperties; height?: number | string; width?: number | string;
}
export interface SpreadsheetRef {
  readonly workbook: Workbook; readonly controller: Controller; readonly sheet: Sheet; /** With `store`: e.g. `await ref.store.flush()`. */ readonly store: StoreSession | null;
  toJSON(): WorkbookJSON; toXlsx(): Uint8Array; toCsv(sheet?: string, options?: SheetCsvOptions): string;
  /** Replace the content. */ load(data: WorkbookJSON | ArrayBuffer | Uint8Array | Workbook): void;
  /** Go to and select e.g. `B2:C5`, `Sheet2!A1` or a defined name. */ select(ref: string): boolean;
  /** Read a value. */ get(ref: string): Scalar; /** Type into cells: text is parsed as if entered, starting with `=` for formulas. */ set(ref: string, value: CellInput | CellInput[][]): void;
  exec(command: string, arg?: unknown): void; undo(): void; redo(): void; focus(): void;
}
export type { Attachment, ChangeSource, Table };

export function toWorkbook(v: SpreadsheetProps['defaultValue']): Workbook {
  if (v instanceof Workbook) return v; if (v instanceof ArrayBuffer || v instanceof Uint8Array) return readXlsx(v);
  if (!v) return new Workbook(); if (!Array.isArray(v)) return fromJSON(v as WorkbookJSON);
  const sheets: SheetInput[] = v.length && !Array.isArray(v[0]) ? (v as SheetInput[]) : [{ name: 'Sheet1', data: v as CellInput[][] }], wb = new Workbook({ empty: true });
  wb.load(() => { const l = sheets.map((s) => wb.loadSheet(s.name)); sheets.forEach((s, i) => wb.setRange(l[i], 0, 0, s.data)); }); wb.recalc(true); return wb;
}

/** The start content, or an empty workbook and a message when it can't be read. */
function startWorkbook(p: SpreadsheetProps): { wb: Workbook; error?: string } {
  try { return { wb: toWorkbook(p.defaultValue) }; } catch (e) { return { wb: new Workbook(), error: `The document could not be opened${e instanceof Error && e.message ? ': ' + e.message.replace(/\.$/, '') : ''}.` }; }
}
const NEVER = () => () => {}, warned = new Set<unknown>();
/** The theme the app asks for, if it can be used. */
function ownTheme(t: SpreadsheetProps['theme']): SheetTheme | undefined {
  if (!t || t === 'light' || t === 'dark' || t === 'auto') return undefined; if (isTheme(t)) return themeOf(t);
  const k = typeof t === 'string' ? t : JSON.stringify(t); if (!warned.has(k)) { warned.add(k); console.warn(`Spreadsheet: ${typeof t === 'string' ? `there is no theme named "${t}". The names are ${Object.keys(THEMES).join(', ')}` : 'a theme needs a name, and its colours as #rrggbb'}.`); } return undefined;
}
/** Values alone, which bring no sizes or formats of their own. */
const plainContent = (v: SpreadsheetProps['defaultValue']) => !v || Array.isArray(v);
/** Height to keep free until the cells are drawn, so that the page doesn't jump. */
const guessHeight = (p: SpreadsheetProps) => { const v = p.defaultValue, n = p.rows ? p.rows.length + 1 : Array.isArray(v) ? (Array.isArray(v[0]) || !v.length ? v.length : (v[0] as SheetInput).data.length) : 6; return Math.min(n || 5, 40) * 35 + 46; };
type BaseProps = SpreadsheetProps & { session?: StoreSession };
interface Mount { live: { current: BaseProps }; root: { current: HTMLDivElement | null }; binding: { current: RowBinding | null }; opened: { current: string }; fresh: { current: Workbook | null }; broken: { current: string }; told: { current: boolean }; own: Workbook | null; setOwn: (w: Workbook) => void; setCtl: (c: Controller | null | ((x: Controller | null) => Controller | null)) => void }
/** Create the controller. It stands outside the component on purpose: a closure made during a render would keep that render, and through it the previous controller and workbook, in memory. */
function mount({ live, root, binding, opened, fresh, broken, told, own, setOwn, setCtl }: Mount): () => void {
  const P = () => live.current, first = () => { const { wb, error } = startWorkbook(P()); broken.current = error ?? ''; return wb; }, bound = () => !!(P().rows || P().columns);
  const wb = P().session?.workbook ?? P().workbook ?? P().collab?.workbook ?? (bound() ? null : own) ?? (fresh.current ??= P().rows || P().columns ? new Workbook() : first());
  const opts: ControllerOptions = {
    get readOnly() { return P().readOnly || P().session?.readOnly; }, get uploadFile() { return P().uploadFile; }, get maxFileSize() { return P().maxFileSize; }, get extendLists() { return P().extendLists; }, get cellImages() { return P().cellImages; }, get printTitle() { return P().fileName; }, get csv() { return P().csv; },
    onButton: (e) => P().onButton?.(e), onError: (m) => P().onError?.(m), get onSave() { const s = P().session; return P().onSave ? () => P().onSave!(wb) : s ? () => { s.flush().then(() => { if (!s.readOnly) c.toast('Saved.'); }, () => {}); } : undefined; },
    get cells() { return P().chrome === 'cells'; }, get headings() { return P().headings; }, get fixedColumns() { return bound(); },
    get openBlocked() { return bound() && !P().onOpen ? "This grid shows the app's own records, so a file can't take their place." : undefined; },
    onOpen: (w, name) => { if (bound()) { P().onOpen?.(w, name); return; } opened.current = name.replace(/\.\w+$/, ''); P().onOpen?.(w, name); if (P().collab || P().session) importWorkbook(wb, w); else if (!P().workbook) setOwn(w); },
  };
  if (P().user) wb.user = P().user!; if (P().locale && P().locale !== wb.locale.id) { wb.locale = getLocale(P().locale!); wb.recalc(true); }
  if (bound()) binding.current = bindRows(wb, () => live.current as any);
  if (P().chrome === 'cells' && root.current && !P().collab) { const el = root.current, s = P().session, k = themeOf(wb.meta.design) ?? ownTheme(P().theme), h = hostLook(el), look = k ? { ...h, font: k.font ?? h.font } : h; if (s) s.onlyHere(() => comfort(wb, look)); else comfort(wb, look, !P().workbook && (bound() || plainContent(P().defaultValue))); }
  const c = new Controller(wb, opts); c.fileName = P().fileName ?? opened.current; const act = wb.meta.active !== undefined && wb.sheetById(wb.meta.active); if (act && !act.meta.hidden) c.sheet = act; if (binding.current) binding.current.home(c);
  let last = c.sel, sheet = c.sheet; const offs = [wb.on('change', (e) => { if (e.ops.length || e.source !== 'load') P().onChange?.({ ...e, workbook: wb }); }), c.subscribe(() => { if (c.sel !== last || c.sheet !== sheet) { last = c.sel; sheet = c.sheet; P().onSelectionChange?.({ sheet: c.sheet.name, ranges: c.sel.ranges, active: { row: c.sel.active.r, column: c.sel.active.c } }); } })];
  c.root = root.current; if (broken.current && wb === fresh.current) { c.failed = broken.current; if (!told.current) { told.current = true; P().onError?.(c.failed); } } setCtl(c); return () => { offs.forEach((f) => f()); binding.current?.dispose(); binding.current = null; c.dispose(); setCtl((x) => (x === c ? null : x)); };
}
const Base = forwardRef(function Spreadsheet(props: BaseProps, ref: Ref<SpreadsheetRef>) {
  const root = useRef<HTMLDivElement>(null), live = useRef(props); live.current = props;
  const [own, setOwn] = useState<Workbook | null>(null), [ctl, setCtl] = useState<Controller | null>(null), [portal, setPortal] = useState<HTMLElement | null>(null), [sysDark, setSysDark] = useState(false), binding = useRef<RowBinding | null>(null), opened = useRef('');
  const design = useSyncExternalStore(ctl?.subscribe ?? NEVER, () => (!ctl || props.themes === false ? undefined : ctl.preview !== undefined ? ctl.preview : ctl.wb.meta.design), () => undefined), colors = useSyncExternalStore(ctl?.subscribe ?? NEVER, () => (!ctl || ctl.preview ? undefined : ctl.preview === null ? THEME : ctl.wb.meta.theme), () => undefined);
  const mode = props.mode ?? (props.theme === 'light' || props.theme === 'dark' || props.theme === 'auto' ? props.theme : undefined), asked = mode === props.theme ? undefined : ownTheme(props.theme), chosen = themeOf(design) ?? asked;
  const cells = props.chrome === 'cells', [look, setLook] = useState<HostLook | null>(null), night = mode === 'dark' || (mode === 'auto' && sysDark) || (cells && !mode && !!look?.dark), tint = /^#[0-9a-f]{6}$/i.test(props.accent ?? '') ? props.accent! : '';
  const skin = useMemo(() => { if (!chosen) return null; const k = skinOf(chosen, night); return tint && chosen === asked ? { ...k, accent: tint, onAccent: inkFor(tint) } : k; }, [chosen, asked, night, tint]), dark = skin ? skin.dark : night, host = useMemo(() => (!cells || !look ? null : skin ? { ...look, dark: skin.dark, bg: skin.paper, fg: skin.ink, font: skin.font ?? look.font } : look.dark === dark ? look : { ...look, dark, bg: dark ? '#1b1d1f' : '#ffffff', fg: dark ? '#e8eaed' : '#1b1f23' }) /* a theme the app asks for wins over the page */, [cells, look, dark, skin]), accent = skin ? skin.accent : tint || (dark ? '#2f9e73' : '#117a55'), vars = useMemo(() => (skin ? { ...skinVars(skin), ...(cells ? { '--xr': skin.radius + 'px' } : null) } : host ? hostVars(host) : null), [skin, host, cells]), palette = useMemo(() => paletteOf(skin, colors, dark), [skin, colors, dark]);
  if (ctl) { ctl.palette = palette; ctl.look = { name: chosen?.name ?? '', skin, list: props.themes === false ? [] : props.themes ?? (Object.keys(THEMES) as ThemeName[]), dark: night }; }
  const picked = useRef<{ c: Controller; t: ThemeChoice | undefined } | null>(null); useEffect(() => { if (!ctl) return; const f = () => { const t = ctl.wb.meta.design, w = picked.current; picked.current = { c: ctl, t }; if (w && w.c === ctl && w.t !== t) live.current.onThemeChange?.(t ?? null); }; f(); return ctl.subscribe(f); }, [ctl]);
  useEffect(() => { if (mode !== 'auto') return; const m = matchMedia('(prefers-color-scheme: dark)'), f = () => setSysDark(m.matches); f(); m.addEventListener('change', f); return () => m.removeEventListener('change', f); }, [mode]);
  useLayoutEffect(() => { injectCss(root.current!, live.current.nonce); }, []);
  useLayoutEffect(() => {
    if (!cells) return; const el = root.current!, read = () => { const n = hostLook(el); setLook((o) => (o && JSON.stringify(o) === JSON.stringify(n) ? o : n)); }; read(); return watchLook(el, read);
  }, [cells]);
  // one controller per workbook; made in an effect so StrictMode and SSR are safe
  const fresh = useRef<Workbook | null>(null), broken = useRef(''), told = useRef(false);
  useEffect(() => mount({ live, root, binding, opened, fresh, broken, told, own, setOwn, setCtl }), [props.workbook, props.collab, props.session, own, !!(props.rows || props.columns)]);
  useEffect(() => { const p = openPortal(root.current!); setPortal(p.el); return p.close; }, []);
  // a click or focus elsewhere on the page keeps what was being typed
  useEffect(() => {
    if (!ctl || !portal) return; const f = (e: Event) => { if (!ctl.edit) return; const p = e.composedPath(); if (!p.includes(root.current!) && !p.includes(portal)) ctl.leave(); };
    document.addEventListener('pointerdown', f, true); document.addEventListener('focusin', f, true); return () => { document.removeEventListener('pointerdown', f, true); document.removeEventListener('focusin', f, true); };
  }, [ctl, portal]);
  // Escape first ends what is open in the spreadsheet; a modal around it would close on the same key
  useEffect(() => {
    if (!ctl || !portal) return; const f = (e: KeyboardEvent) => { const t = e.composedPath()[0] as Node | undefined; if (e.key !== 'Escape' || !t || !(root.current?.contains(t) || portal.contains(t))) return; const box = t instanceof HTMLElement && t.matches('input,textarea,select') && t.getAttribute('aria-roledescription') !== 'spreadsheet'; if (box || ctl.edit || ctl.menu || ctl.dialog || ctl.clip || ctl.record || ctl.viewer || ctl.painter || ctl.drawing || ctl.traces.length || ctl.panel?.type === 'find' || portal.childElementCount) e.preventDefault(); };
    window.addEventListener('keydown', f, true); return () => window.removeEventListener('keydown', f, true);
  }, [ctl, portal]);
  useLayoutEffect(() => { if (portal) { portal.className = cx('xts-root xts-portal', dark && 'xts-dark', skin && 'xts-skin'); portal.style.fontFamily = host?.font ?? ''; for (const [k, v] of Object.entries({ ...NO_VARS, ...vars })) portal.style.setProperty(k, v); portal.style.setProperty('--xa', accent); } }, [portal, dark, accent, host, skin, vars]);
  const local = useRef(false); useEffect(() => { const w = ctl?.wb, to = props.locale ?? (local.current ? 'en-US' : undefined); local.current = !!props.locale; if (w && to && w.locale.id !== to) { w.locale = getLocale(to); w.recalc(true); ctl.notify(); } }, [props.locale, ctl]);
  useEffect(() => { if (props.readOnly && ctl?.edit) ctl.cancelEdit(); }, [props.readOnly, ctl]);
  useEffect(() => { binding.current?.sync(); }, [props.rows, props.columns, ctl]);
  useEffect(() => { if (ctl && !props.collab) { ctl.cursors = props.cursors ?? []; ctl.notify(); } }, [ctl, props.cursors, props.collab, props.readOnly]);
  useEffect(() => {
    const k = props.collab; if (!ctl || !k) return; let last: unknown = null, at: unknown = null;
    const peers = () => { ctl.collab = k; ctl.cursors = k.peers.flatMap((p) => { const s = p.sheet !== undefined && ctl.wb.sheetById(p.sheet); return s && p.ranges?.length ? [{ id: p.id, name: p.name, color: p.color, sheet: s.name, ranges: p.ranges }] : []; }); ctl.notify(); };
    const sel = () => { if (ctl.sel === last && ctl.sheet === at) return; last = ctl.sel; at = ctl.sheet; k.select(ctl.sheet.id, ctl.sel.ranges); };
    const offs = [k.subscribe(peers), ctl.subscribe(sel)]; peers(); sel(); return () => { offs.forEach((f) => f()); ctl.collab = null; ctl.cursors = []; };
  }, [ctl, props.collab]);
  useEffect(() => {
    const k = props.session; if (!ctl || !k) return; ctl.store = k; let was = k.status;
    const f = () => {
      live.current.onStoreStatus?.({ status: k.status, unsaved: k.unsaved, error: k.error }); ctl.notify(); if (k.status === was || k.status === 'saving') return; const back = was === 'offline' || was === 'refused'; was = k.status;
      if (was === 'offline') ctl.toast('Your changes are not saved yet. Trying again…', 'error'); else if (was === 'refused') ctl.toast(`Your changes are not saved. ${k.error?.message ?? ''}`.trim(), 'error', { label: 'Try again', run: () => void k.flush().catch(() => {}) }); else if (back) ctl.toast('Your changes are saved.');
    };
    const ask = (e: BeforeUnloadEvent) => { if (!k.unsaved || k.readOnly) return; e.preventDefault(); void k.flush().catch(() => {}); /* asks, and saves meanwhile */ }; window.addEventListener('beforeunload', ask); live.current.onStoreStatus?.({ status: k.status, unsaved: k.unsaved, error: k.error }); ctl.notify();
    const off = k.subscribe(f); return () => { off(); window.removeEventListener('beforeunload', ask); ctl.store = null; };
  }, [ctl, props.session]);
  useEffect(() => { const u = props.users; if (!ctl || !u || props.collab?.status === 'online') return; const now = ctl.wb.meta.users; if (JSON.stringify(now) !== JSON.stringify(u)) { ctl.wb.meta = { ...ctl.wb.meta, users: u }; ctl.notify(); } }, [ctl, props.users]);
  useEffect(() => { if (ctl && props.user) ctl.wb.user = props.user; if (ctl && props.fileName) ctl.fileName = props.fileName; }, [ctl, props.user, props.fileName]);
  useEffect(() => { if (ctl && props.autoFocus) ctl.focus(); }, [ctl, portal]);
  const api = useMemo(() => {
    const c = ctl!; if (!c) return null as unknown as SpreadsheetRef;
    const at = (t: string) => { const v = c.wb.evaluate(t, c.sheet, 0, 0); if (!v || typeof v !== 'object' || !('r1' in v) || !('sheet' in v)) throw new Error(`${t} is not a cell reference.`); return v as Range & { sheet: Sheet }; };
    return { get workbook() { return c.wb; }, get controller() { return c; }, get sheet() { return c.sheet; }, get store() { return live.current.session ?? null; }, toJSON: () => toJSON(c.wb), toXlsx: () => writeXlsx(c.wb), toCsv: (s, o) => { const q = s === undefined ? c.sheet : c.wb.sheet(s); if (!q) throw new Error(`There is no sheet named "${s}".`); return sheetToCsv(q, o); }, load: (d) => {
      const p = live.current; if (p.rows || p.columns) throw new Error('load() would replace the table bound to `rows`. Pass new `rows` instead.'); const w = d instanceof Workbook ? d : toWorkbook(d);
      if (p.collab || p.session) { const was = c.wb.sheets.slice(); c.wb.transact('Open', () => { importWorkbook(c.wb, w); for (const s of was) c.wb.removeSheet(s); }); } else if (p.workbook) fromJSON(JSON.parse(JSON.stringify(toJSON(w))), c.wb); else setOwn(w);
    }, select: (t) => c.goTo(t), get: (t) => { const g = at(t); return g.sheet.value(g.r1, g.c1); }, set: (t, v) => { const g = at(t); c.wb.transact('Set Cells', () => (Array.isArray(v) ? v : [[v]]).forEach((l, i) => l.forEach((x, j) => { if (typeof x === 'string') setInput(g.sheet, g.r1 + i, g.c1 + j, x); else c.wb.setRange(g.sheet, g.r1 + i, g.c1 + j, [[x]]); }))); }, exec: (n, a) => c.exec(n, a), undo: () => c.exec('undo'), redo: () => c.exec('redo'), focus: () => c.focus() } as SpreadsheetRef;
  }, [ctl]);
  useImperativeHandle(ref, () => api, [api]); useEffect(() => { if (api) live.current.onReady?.(api); }, [api]);
  const ui = useMemo(() => (ctl ? { ctl, dark, accent, portal, host, skin, palette } : null), [ctl, dark, accent, portal, host, skin, palette]);
  return (
    <div ref={root} className={cx('xts-root xts-app', cells && 'xts-cells', dark && 'xts-dark', skin && 'xts-skin', props.className)} style={{ ...vars, '--xa': accent, height: props.height ?? (cells ? undefined : '100%'), width: props.width, ...(cells ? { maxHeight: props.maxHeight, minHeight: ctl ? undefined : props.height === undefined ? guessHeight(props) : undefined, ...(host ? { fontFamily: host.font } : null) } : null), ...props.style } as CSSProperties} data-testid="spreadsheet">
      {ui && portal && <Boundary><Ctx.Provider value={ui}><Shell p={props} /></Ctx.Provider></Boundary>}
    </div>
  );
});

/** Opens the store, and shows the spreadsheet when the cells are there. */
const Stored = forwardRef(function Stored(p: SpreadsheetProps, ref: Ref<SpreadsheetRef>) {
  const live = useRef(p); live.current = p; const [s, setS] = useState<{ session?: StoreSession; error?: string }>({}), [turn, setTurn] = useState(0), id = p.store!.key ?? p.store, root = useRef<HTMLDivElement>(null);
  useEffect(() => {
    let off = false, open: StoreSession | null = null; const st = live.current.store!, now = () => live.current.store ?? st; setS({});
    // the latest store is asked, so that its headers may change from render to render
    const proxy: Store = { load: (r) => now().load(r), save: st.save && ((d) => now().save!(d)), subscribe: st.subscribe && ((f) => st.subscribe!(f)), poll: st.poll };
    openStore(proxy, { seed: () => toWorkbook(live.current.defaultValue) }).then((x) => { if (off) { void x.close().catch(() => {}); return; } open = x; setS({ session: x }); }, (e) => { if (off) return; const m = `The document could not be opened${e instanceof Error && e.message ? ': ' + e.message.replace(/\.$/, '') : ''}.`; setS({ error: m }); live.current.onError?.(m); });
    return () => { off = true; void open?.close().catch(() => {}); };
  }, [id, turn]);
  useLayoutEffect(() => { if (!s.session && root.current) injectCss(root.current, live.current.nonce); }, [s.session]);
  if (s.session) return <Base {...p} key={turn} session={s.session} ref={ref} />;
  const cells = p.chrome === 'cells'; return (
    <div ref={root} className={cx('xts-root xts-app', cells && 'xts-cells', p.theme === 'dark' && 'xts-dark', p.className)} style={{ height: p.height ?? (cells ? undefined : '100%'), width: p.width, ...(cells && p.height === undefined ? { minHeight: s.error ? undefined : guessHeight(p), maxHeight: p.maxHeight } : null), ...p.style }} data-testid="spreadsheet" aria-busy={!s.error}>
      {s.error ? <div role="alert" style={{ padding: 24, display: 'grid', gap: 10, justifyItems: 'start' }}><b>{s.error}</b><Btn label="Try again" title="Try again" onClick={() => setTurn((n) => n + 1)} /></div> : <span className="xts-sr" role="status">Loading…</span>}
    </div>
  );
});
/** Excel-grade spreadsheet with Airtable-style tables. Renders nothing but a placeholder on the server. */
export const Spreadsheet = forwardRef(function Spreadsheet(p: SpreadsheetProps, ref: Ref<SpreadsheetRef>) { return p.store && !p.workbook && !p.collab && !p.rows && !p.columns ? <Stored {...p} ref={ref} /> : <Base {...p} ref={ref} />; }) as <Row extends object = any>(p: SpreadsheetProps<Row> & { ref?: Ref<SpreadsheetRef> }) => ReactNode;

function Shell({ p }: { p: SpreadsheetProps }) {
  const c = useCtl(), full = (p.chrome ?? 'full') === 'full', cells = p.chrome === 'cells', min = p.chrome === 'minimal' || cells, { portal } = useUi(), v = viewOf(c), grid = !v;
  // little room: the ribbon folds to its tabs, then only the formula bar, cells and sheet tabs are left
  useEffect(() => {
    const el = c.root; if (!el || cells) return; let folded: { ribbon: boolean; viewRibbon: boolean } | null = null;
    const ro = new ResizeObserver(() => { const h = el.clientHeight; if (!h) return; el.classList.toggle('xts-tiny', h < 290); if (h < 430 && !folded) { folded = { ribbon: c.ui.ribbon, viewRibbon: c.ui.viewRibbon }; c.ui = { ...c.ui, ribbon: false, viewRibbon: false }; c.notify(); } else if (h >= 430 && folded) { c.ui = { ...c.ui, ribbon: c.ui.ribbon || folded.ribbon, viewRibbon: c.ui.viewRibbon || folded.viewRibbon }; folded = null; c.notify(); } });
    ro.observe(el); return () => ro.disconnect();
  }, [c, cells]);
  if (c.failed) return <div role="alert" style={{ padding: 24, display: 'grid', gap: 10, justifyItems: 'start' }}><b>{c.failed}</b><span className="xts-hint">The file may be damaged, or not a spreadsheet.</span><Btn label="Start with an empty workbook" title="Start with an empty workbook" onClick={() => { c.failed = ''; c.notify(); }} /></div>;
  return (<>
    {(p.ribbon ?? full) && <Ribbon left={p.toolbarLeft} right={p.toolbarRight} />}
    <ViewBar />
    {(p.formulaBar ?? !min) && c.ui.bar && grid && <FormulaBar />}
    <div className="xts-main">{grid ? <Grid /> : <ViewArea />}{cells && portal ? createPortal(<Panels />, portal) : <Panels />}</div>
    {(p.sheetTabs ?? !min) && <SheetTabs />}
    {(p.statusBar ?? !min) && <StatusBar />}
    <Menus extra={p.menuItems} /><Dialogs /><RecordDialog /><FileViewer />
    <div className="xts-toasts" role="status" aria-live="polite">{c.toasts.map((t) => <div key={t.id} className={cx('xts-toast', t.kind === 'error' && 'xts-error')}>{t.kind !== 'info' && <Icon name={t.kind === 'error' ? 'triangle-alert' : 'check'} />}<span>{t.text}</span>{t.action && <button type="button" onClick={t.action.run}>{t.action.label}</button>}</div>)}</div>
  </>);
}
/** A crash in the interface must not take the host page down or lose the workbook. */
class Boundary extends Component<{ children: ReactNode }, { err: Error | null }> {
  state = { err: null as Error | null }; static getDerivedStateFromError(err: Error) { return { err }; }
  render() { return this.state.err ? <div style={{ padding: 24, display: 'grid', gap: 10, justifyItems: 'start' }} role="alert"><b>The spreadsheet view stopped working.</b><span className="xts-hint">{this.state.err.message}. Your data is still in memory.</span><Btn label="Reload view" title="Reload view" onClick={() => this.setState({ err: null })} /></div> : this.props.children; }
}
