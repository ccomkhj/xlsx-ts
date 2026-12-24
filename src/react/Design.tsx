import { useEffect, useMemo, useRef, useState, type CSSProperties } from 'react';
import { rangeName } from '../core/address.js';
import { DECORATIONS, partsOfBlock, type Decoration } from '../core/decorate.js';
import { shadeOf, THEME, type Palette } from '../core/tables.js';
import { blendHex, contrast, skinOf, themeOf, type SheetTheme, type Skin, type ThemeChoice } from '../core/themes.js';
import { blockOf } from './commands.js';
import type { Controller } from './controller.js';
import { Btn, Check, cx, Field, Fields, Icon, Pick, useCtl } from './ui.js';

const keep = (e: { preventDefault(): void }) => e.preventDefault();
const same = (a: ThemeChoice | null | undefined, b: ThemeChoice | null | undefined) => a === b || (!!a && !!b && typeof a === 'object' && typeof b === 'object' && JSON.stringify(a) === JSON.stringify(b));
/** A few cells in the look of a theme. */
function Sample({ k, dark }: { k: Skin | null; dark: boolean }) {
  const bg = k?.paper ?? (dark ? '#1b1d1f' : '#ffffff'), line = k?.line ?? (dark ? '#33373b' : '#e1e4e7'), side = k?.lines !== 'rows' && k?.lines !== 'none', row = (i: number): CSSProperties => ({ background: k?.band && i % 2 ? k.band : undefined, borderTop: k?.lines === 'none' ? undefined : `1px solid ${line}` });
  return <span className="xts-sample" aria-hidden="true" style={{ background: bg, color: k?.ink ?? (dark ? '#e8eaed' : '#1b1f23'), fontFamily: k?.font }}>
    <span style={{ background: k?.headBg ?? (dark ? '#25282b' : '#f5f6f7'), color: k?.headInk }}><b>Item</b><b>Sum</b></span>
    {['12', '48'].map((n, i) => <span key={n} style={row(i)}><i style={{ borderRight: side ? `1px solid ${line}` : undefined }}>{i ? 'Tea' : 'Aa'}</i><i>{n}</i></span>)}
    <span className="xts-dots">{(k?.palette ?? THEME).slice(4, 10).map((c, i) => <u key={i} style={{ background: c }} />)}</span>
  </span>;
}
/** Shows a theme on the sheet while the pointer or the focus rests on it. */
function usePreview(c: Controller) {
  const t = useRef(0), show = (v: ThemeChoice | null | undefined) => { clearTimeout(t.current); t.current = window.setTimeout(() => { if (c.preview === v) return; c.preview = v; c.notify(); }, v === undefined ? 60 : 140); };
  useEffect(() => () => { clearTimeout(t.current); if (c.preview !== undefined) { c.preview = undefined; c.notify(); } }, [c]);
  return { show, stop: () => { clearTimeout(t.current); c.preview = undefined; } };
}
export function ThemeList({ strip }: { strip?: boolean }) {
  const c = useCtl(), p = usePreview(c), cur = c.wb.meta.design ?? null, own = cur && typeof cur === 'object' && !c.look.list.some((t) => same(t, cur)) ? [cur] : [], every: (ThemeChoice | null)[] = [null, ...own, ...c.look.list], head = every.slice(0, 5), all = !strip || every.length < 7 ? every : head.some((t) => same(t, cur)) ? head : [...head.slice(0, 4), cur];
  return <div className={strip ? 'xts-themes xts-choices' : 'xts-themes'} role="group" aria-label="Themes" onPointerLeave={() => p.show(undefined)} onBlur={() => p.show(undefined)}>{all.map((t) => {
    const s = themeOf(t), name = s?.name ?? 'Default', on = same(cur, t); if (t && !s) return null;
    return <button key={typeof t === 'string' ? t : name} type="button" className={cx('xts-theme', on && 'xts-on')} aria-pressed={on} title={name} onMouseDown={keep} onPointerEnter={(e) => { if (e.pointerType === 'mouse') p.show(t); }} onFocus={(e) => { if (e.currentTarget.matches(':focus-visible')) p.show(t); }} onClick={() => { p.stop(); c.exec('theme', t); }}><Sample k={s ? skinOf(s, c.look.dark) : null} dark={c.look.dark} /><span>{name}</span></button>;
  })}</div>;
}
/** A small table in one of the ways to decorate. */
function Mini({ how, k, p }: { how: Decoration; k: number; p: Palette }) {
  const a = 3 + k, t = (x: number) => shadeOf(p, a, x), A = shadeOf(p, a), W = p.paper ?? '#ffffff', line = (w: number, x: string) => `${w}px solid ${x}`;
  const L: Record<Decoration, { head: CSSProperties; row: (i: number) => CSSProperties; foot?: CSSProperties; box?: CSSProperties; cell?: CSSProperties }> = {
    clean: { head: { color: t(-0.25), borderBottom: line(2, A) }, row: () => ({ borderBottom: line(1, t(0.8)) }) }, banner: { head: { background: A, color: '#fff' }, row: () => ({ borderBottom: line(1, t(0.8)) }), foot: { borderTop: line(2, A), borderBottom: line(2, A) } },
    stripes: { head: { background: A, color: '#fff' }, row: (i) => ({ background: i % 2 ? undefined : t(0.8) }), foot: { borderTop: line(2, A) } }, soft: { head: { background: t(0.72), color: t(-0.4) }, row: () => ({ background: t(0.9) }), foot: { background: t(0.72) } },
    boxed: { head: { background: t(0.85), color: t(-0.4) }, row: () => ({ borderTop: line(1, t(0.6)) }), foot: { borderTop: line(2, A) }, box: { border: line(2, A) }, cell: { borderRight: line(1, t(0.6)) } }, tiles: { head: { background: A, color: '#fff' }, row: () => ({ background: t(0.85), borderTop: line(2, W) }), foot: { background: t(0.65), borderTop: line(2, W) }, cell: { borderRight: line(2, W) } },
    report: { head: { borderTop: line(2, t(-0.4)), borderBottom: line(1, t(-0.4)) }, row: () => ({}), foot: { borderTop: line(1, t(-0.4)), borderBottom: `3px double ${t(-0.4)}` } }, headline: { head: { color: A, borderBottom: line(3, A), flex: 1.5 }, row: () => ({}), foot: { color: A, borderTop: line(1, A) } },
  }, q = L[how], bars = (w: number[], bold?: boolean) => w.map((n, i) => <i key={i} style={i < 2 ? q.cell : undefined}><b style={{ width: `${n}%`, height: bold ? 3 : 2 }} /></i>);
  return <span className="xts-mini" aria-hidden="true" style={{ background: W, color: p.ink ?? '#555', ...q.box }}><span style={q.head}>{bars([70, 55, 60], true)}</span>{[0, 1, 2].map((i) => <span key={i} style={q.row(i)}>{bars([[60, 40, 50], [75, 55, 35], [50, 45, 55]][i])}</span>)}<span style={q.foot}>{bars([45, 50, 60], true)}</span></span>;
}
let color = 1;
export function Decorations({ strip, header, total, onDone }: { strip?: boolean; header?: boolean; total?: boolean; onDone?: () => void }) {
  const c = useCtl(), [k, setK] = useState(color), p = c.palette ?? THEME, go = (how: Decoration | null) => { c.exec('decorate', { how, color: k, header, total }); onDone?.(); };
  const dots = <span className="xts-dots xts-pick" role="radiogroup" aria-label="Color">{[1, 2, 3, 4, 5, 6].map((n) => <button key={n} type="button" role="radio" aria-checked={k === n} aria-label={`Color ${n}`} title={`Color ${n}`} className={cx(k === n && 'xts-on')} style={{ background: shadeOf(p, 3 + n) }} onMouseDown={keep} onClick={() => { color = n; setK(n); }} />)}</span>;
  const list = <div className={strip ? 'xts-decos xts-choices' : 'xts-decos'} role="group" aria-label="Decorations">{DECORATIONS.map((d) => <button key={d.id} type="button" className="xts-deco" title={d.label} onMouseDown={keep} onClick={() => go(d.id)}><Mini how={d.id} k={k} p={p} /><span>{d.label}</span></button>)}</div>;
  if (strip) return <>{list}<div className="xts-rows"><div className="xts-row">{dots}</div><div className="xts-row"><Btn icon="eraser" label="Remove" title="Remove the decoration" onClick={() => go(null)} /></div></div></>;
  return <>{dots}{list}<Btn icon="eraser" label="Remove the decoration" title="Remove the decoration" className="xts-wide" onClick={() => go(null)} /></>;
}

const FONT_LIST: [string, string][] = [['', 'As the theme'], ['Inter, "Segoe UI", "Helvetica Neue", Arial, sans-serif', 'Sans serif'], ['"Iowan Old Style", Palatino, "Palatino Linotype", "Book Antiqua", Charter, "Bitstream Charter", Cambria, serif', 'Serif'], ['"SF Pro Rounded", ui-rounded, Nunito, Quicksand, "Segoe UI", Inter, sans-serif', 'Rounded'], ['"JetBrains Mono", "SF Mono", ui-monospace, Menlo, Consolas, "Liberation Mono", monospace', 'Typewriter']];
/** One's own colours, starting from the look in effect. */
function Customize({ c }: { c: Controller }) {
  const k = c.look.skin, cur = c.wb.meta.design, was = themeOf(cur), dark = c.look.dark, now = { paper: k?.paper ?? (dark ? '#1b1d1f' : '#ffffff'), ink: k?.ink ?? (dark ? '#e8eaed' : '#1b1f23'), accent: k?.accent ?? '#117a55' };
  const put = (x: Partial<SheetTheme>) => {
    const b: SheetTheme = typeof cur === 'object' && was ? { ...was } : { name: 'My theme', ...now, colors: k?.palette.slice(4, 10), lines: k?.lines, font: k?.font, size: k?.size, radius: k?.radius, header: k ? { bg: k.headBg, ink: k.headInk } : undefined, band: k?.band, panel: k?.panel, line: k?.line }, n: SheetTheme = { ...b, ...now, ...x, name: 'My theme' };
    if (x.accent) { n.colors = [x.accent, ...(b.colors ?? []).slice(1)]; delete n.header; delete n.band; } if (x.paper || x.ink) { delete n.panel; delete n.line; delete n.band; delete n.header; } if (x.font === '') delete n.font; if (/mono/i.test(x.font ?? '')) n.size = 9.5; else if (x.font !== undefined) delete n.size; delete n.dark; for (const q of Object.keys(n) as (keyof SheetTheme)[]) if (n[q] === undefined) delete n[q]; c.exec('theme', n);
  };
  const Well = ({ l, f }: { l: string; f: 'paper' | 'ink' | 'accent' }) => <label className="xts-well"><input type="color" aria-label={l} defaultValue={now[f]} key={now[f]} onBlur={(e) => { if (e.target.value !== now[f]) put({ [f]: e.target.value }); }} ref={(el) => { if (el) el.onchange = () => { if (el.value !== now[f]) put({ [f]: el.value }); }; }} /><span>{l}</span></label>;
  return <><div className="xts-wells">{Well({ l: 'Paper', f: 'paper' })}{Well({ l: 'Text', f: 'ink' })}{Well({ l: 'Accent', f: 'accent' })}</div>
    {contrast(now.paper, now.ink) < 4.5 && <p className="xts-hint" role="status">The text is hard to read on this paper.</p>}
    <div className="xts-cols"><Field label="Font"><Pick title="Theme font" value={FONT_LIST.some((f) => f[0] === k?.font) ? k!.font! : ''} onChange={(font) => put({ font })} options={FONT_LIST} /></Field><Field label="Lines"><Pick title="Lines" value={k?.lines ?? 'all'} onChange={(lines) => put({ lines })} options={[['all', 'All'], ['rows', 'Between rows'], ['none', 'None']]} /></Field></div>
    <Check on={!!k?.band} onChange={(v) => put({ band: v ? blendHex(now.paper, now.accent, 0.06) : undefined })}>Shade every other row</Check></>;
}
/** Themes, decoration of the cells and what lies behind them. */
export function DesignPanel({ c }: { c: Controller }) {
  const g = blockOf(c), key = `${c.sheet.id} ${g.r1} ${g.c1} ${g.r2} ${g.c2}`, guess = useMemo(() => partsOfBlock(c.sheet, g), [key, c.wb.version]), [own, setOwn] = useState<{ key: string; header?: boolean; total?: boolean }>({ key }), mine = own.key === key ? own : { key }, [more, setMore] = useState(false), header = mine.header ?? guess.header, total = mine.total ?? guess.total, table = c.sheet.tableAt(c.sel.active.r, c.sel.active.c), b = c.sheet.meta.background, rows = g.r2 > g.r1;
  if (c.readOnly) return <p className="xts-hint">This spreadsheet can only be read.</p>;
  return <>
    {!!c.look.list.length && <><ThemeList /><button type="button" className="xts-menu-item xts-fold" aria-expanded={more} onClick={() => setMore(!more)}><Icon name={more ? 'chevron-down' : 'chevron-right'} size={14} />Colors and font of your own</button>{more && <Customize c={c} />}</>}
    <h3>Decorate {table ? table.name : rangeName(g)}</h3><Decorations header={header} total={total} />
    {!table && rows && <div className="xts-line"><Check on={header} onChange={(v) => setOwn({ ...mine, header: v })}>Header row</Check><Check on={total} onChange={(v) => setOwn({ ...mine, total: v })}>Total row</Check></div>}
    <h3>Behind the cells</h3><Check on={c.sheet.meta.gridlines} onChange={() => c.exec('gridlines')}>Lines between cells</Check>
    <Fields label="Picture">{b ? <div className="xts-line"><img className="xts-back" src={/^https?:/i.test(b.src) && c.imageState(b.src) !== 'show' ? undefined : b.src} alt="" /><input type="range" aria-label="Strength of the picture" min={5} max={100} value={Math.round((b.strength ?? 0.25) * 100)} onChange={(e) => c.exec('backgroundStrength', +e.target.value / 100)} /><Btn icon="trash-2" title="Remove the picture" onClick={() => c.exec('background', null)} /></div> : <button type="button" className="xts-button" onClick={() => c.exec('background')}><Icon name="image-plus" size={15} />Choose a picture…</button>}</Fields>
  </>;
}
