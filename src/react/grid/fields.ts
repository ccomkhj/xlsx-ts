import type { Attachment, TableColumn } from '../../core/model.js';
import type { Scalar } from '../../core/formula/values.js';
import { splitMulti } from '../../core/fields.js';
import { ellipsis, measure } from './text.js';
import type { GridTheme } from './theme.js';

export interface Box { x: number; y: number; w: number; h: number }
/** Loads images once and repaints when they arrive. */
export class ImageCache {
  private m = new Map<string, HTMLImageElement | 'bad'>();
  constructor(private onload: () => void) {}
  failed(url: string) { return this.m.get(url) === 'bad'; }
  get(url: string, quiet = false): HTMLImageElement | null {
    const h = this.m.get(url);
    if (h) return h !== 'bad' && h.complete && h.naturalWidth ? h : null;
    const i = new Image(); this.m.set(url, i);
    i.onload = this.onload; i.onerror = () => { this.m.set(url, 'bad'); this.onload(); }; if (quiet) i.referrerPolicy = 'no-referrer';
    i.src = url;
    return null;
  }
}
export const FILE_COLORS: [RegExp, string, string][] = [
  [/pdf/, '#d93025', 'PDF'], [/word|document|rtf/, '#2b579a', 'DOC'], [/sheet|excel|csv/, '#107c41', 'XLS'], [/presentation|powerpoint/, '#c43e1c', 'PPT'], [/video/, '#7b3fe4', 'VID'],
  [/audio/, '#c2410c', 'AUD'], [/zip|compress|tar/, '#8a6d00', 'ZIP'], [/json|javascript|xml|html/, '#0f766e', '</>'], [/text/, '#5f6b76', 'TXT'],
];
export const fileBadge = (a: Pick<Attachment, 'type' | 'name'>): { color: string; label: string } => {
  const h = FILE_COLORS.find(([re]) => re.test(a.type)), ext = a.name.includes('.') ? a.name.split('.').pop()!.toUpperCase().slice(0, 4) : 'FILE';
  return { color: h?.[1] ?? '#5f6b76', label: h ? (ext.length <= 4 ? ext : h[2]) : ext };
};
const hash = (s: string) => { let h = 0; for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) | 0; return Math.abs(h); };
const AVATARS = ['#1f6feb', '#8250df', '#bf3989', '#1a7f37', '#bc4c00', '#0f8b8d', '#9a6700', '#cf222e'];
export const avatarColor = (n: string) => AVATARS[hash(n) % AVATARS.length];
export const initials = (n: string) => n.split(/\s+/).map((x) => x[0]).slice(0, 2).join('').toUpperCase();

export function rr(c: CanvasRenderingContext2D, x: number, y: number, w: number, h: number, r: number) { c.beginPath(); if (c.roundRect) c.roundRect(x, y, w, h, r); else c.rect(x, y, w, h); }
export function star(c: CanvasRenderingContext2D, x: number, y: number, r: number) {
  c.beginPath();
  for (let i = 0; i < 10; i++) { const a = -Math.PI / 2 + (i * Math.PI) / 5, q = i % 2 ? r * 0.45 : r; c.lineTo(x + Math.cos(a) * q, y + Math.sin(a) * q); }
  c.closePath();
}
function heart(c: CanvasRenderingContext2D, x: number, y: number, r: number) { c.beginPath(); c.moveTo(x, y + r * 0.9); c.bezierCurveTo(x - r * 1.5, y - r * 0.2, x - r * 0.7, y - r * 1.2, x, y - r * 0.35); c.bezierCurveTo(x + r * 0.7, y - r * 1.2, x + r * 1.5, y - r * 0.2, x, y + r * 0.9); c.closePath(); }
function flag(c: CanvasRenderingContext2D, x: number, y: number, r: number) { c.beginPath(); c.rect(x - r * 0.7, y - r, r * 0.25, r * 2); c.moveTo(x - r * 0.45, y - r); c.lineTo(x + r * 0.85, y - r * 0.4); c.lineTo(x - r * 0.45, y + r * 0.2); c.closePath(); }

export function checkbox(c: CanvasRenderingContext2D, b: Box, on: boolean, t: GridTheme, z: number, align: 'left' | 'center' | 'right' = 'center') {
  const s = Math.min(15 * z, b.h - 4), x = align === 'left' ? b.x + 4 * z : align === 'right' ? b.x + b.w - s - 5 * z : b.x + (b.w - s) / 2, y = b.y + (b.h - s) / 2;
  rr(c, x + 0.5, y + 0.5, s - 1, s - 1, 3 * z);
  if (on) { c.fillStyle = t.accent; c.fill(); c.strokeStyle = t.onAccent ?? '#fff'; c.lineWidth = Math.max(1.5, 1.8 * z); c.beginPath(); c.moveTo(x + s * 0.24, y + s * 0.52); c.lineTo(x + s * 0.43, y + s * 0.71); c.lineTo(x + s * 0.77, y + s * 0.31); c.stroke(); }
  else { c.strokeStyle = t.ctl; c.lineWidth = 1.2; c.stroke(); }
  return { x, y, w: s, h: s };
}
export interface FieldHit { box: Box; kind: 'check' | 'rating' | 'image' | 'file' | 'addFile' | 'link' | 'button' | 'record'; index: number; value?: string }

/** Paint a typed cell. Returns true when it handled the content; `hits` collects clickable zones. */
export function paintField(c: CanvasRenderingContext2D, col: TableColumn, v: Scalar, text: string, files: Attachment[] | undefined, b: Box, t: GridTheme, z: number, img: ImageCache, font: string, active: boolean, hits?: FieldHit[], names?: string[]): boolean {
  const pad = (t.cells?.pad ?? 4) * z, mid = b.y + b.h / 2;
  switch (col.type) {
    case 'checkbox': { const q = checkbox(c, b, v === true, t, z); hits?.push({ box: q, kind: 'check', index: 0 }); return true; }
    case 'rating': {
      const max = col.options?.max ?? 5, n = typeof v === 'number' ? v : 0, s = Math.min(15 * z, b.h - 5, (b.w - pad * 2) / max), color = col.options?.color ?? '#e8a200', sh = col.options?.ratingIcon === 'heart' ? heart : col.options?.ratingIcon === 'flag' ? flag : star;
      for (let i = 0; i < max; i++) { const x = b.x + pad + s * i + s / 2; if (i < n || active) { sh(c, x, mid, s * 0.44); c.fillStyle = i < n ? color : t.dark ? '#3a3f44' : '#e3e6e9'; c.fill(); } hits?.push({ box: { x: x - s / 2, y: b.y, w: s, h: b.h }, kind: 'rating', index: i + 1 }); }
      return true;
    }
    case 'progress': {
      if (typeof v !== 'number') return v === null;
      const f = Math.max(0, Math.min(1, v)), lab = text || Math.round(v * 100) + '%', lw = measure(font, '100%') + 6 * z, w = Math.max(10, b.w - pad * 2 - lw), h = Math.max(4, 6 * z);
      rr(c, b.x + pad, mid - h / 2, w, h, h / 2); c.fillStyle = t.dark ? '#3a3f44' : '#e6e9ec'; c.fill();
      if (f > 0) { rr(c, b.x + pad, mid - h / 2, Math.max(h, w * f), h, h / 2); c.fillStyle = col.options?.color ?? t.accent; c.fill(); }
      c.font = font; c.fillStyle = t.fg; c.textAlign = 'right'; c.textBaseline = 'middle'; c.fillText(/%/.test(lab) ? lab : Math.round(v * 100) + '%', b.x + b.w - pad, mid + 0.5); return true;
    }
    case 'singleSelect': case 'multiSelect': case 'user': case 'link': {
      const parts = names ?? (col.type === 'singleSelect' ? (text ? [text] : []) : splitMulti(typeof v === 'string' ? v : text));
      const h = Math.min(18 * z, b.h - 3), f = font; let x = b.x + pad, y = b.y + (b.h - h) / 2;
      const rowsFit = Math.max(1, Math.floor((b.h - 2) / (h + 3 * z)));
      if (rowsFit > 1) y = b.y + 3 * z;
      let line = 1;
      c.font = f; c.textAlign = 'left'; c.textBaseline = 'middle';
      parts.forEach((p, i) => {
        const user = col.type === 'user', av = user ? h : 0, avail = b.x + b.w - pad, w0 = measure(f, p) + 14 * z + av;
        if (x + w0 > avail && x > b.x + pad && line < rowsFit) { line++; x = b.x + pad; y += h + 3 * z; }
        if (x + 18 * z > avail) return;
        const w = Math.min(w0, avail - x), opt = col.options?.options?.find((o) => o.name.toLowerCase() === p.toLowerCase());
        rr(c, x, y, w, h, col.type === 'link' ? 4 * z : h / 2);
        c.fillStyle = user || col.type === 'link' ? (t.dark ? '#363b40' : '#eceff1') : opt?.color ?? '#dfe3e8'; c.fill();
        if (user) { c.beginPath(); c.arc(x + h / 2, y + h / 2, h / 2, 0, 7); c.fillStyle = avatarColor(p); c.fill(); c.fillStyle = '#fff'; c.font = `600 ${8.5 * z}px ${t.font}`; c.textAlign = 'center'; c.fillText(initials(p), x + h / 2, y + h / 2 + 0.5); c.font = f; c.textAlign = 'left'; }
        c.fillStyle = user || col.type === 'link' ? t.fg : t.chipFg;
        c.fillText(ellipsis(f, p, w - av - 12 * z), x + av + (user ? 5 : 7) * z, y + h / 2 + 0.5);
        if (col.type === 'link') hits?.push({ box: { x, y, w, h }, kind: 'record', index: i, value: p });
        x += w + 4 * z;
      });
      return true;
    }
    case 'attachment': return paintFiles(c, files ?? [], b, t, z, img, active, hits);
    case 'url': case 'email': case 'phone': {
      if (!text) return true;
      c.font = font; c.fillStyle = t.link; c.textAlign = 'left'; c.textBaseline = 'middle';
      const s = ellipsis(font, col.type === 'url' ? text.replace(/^https?:\/\/(www\.)?/, '').replace(/\/$/, '') : text, b.w - pad * 2), w = measure(font, s);
      c.fillText(s, b.x + pad, mid + 0.5); c.fillRect(b.x + pad, mid + 7 * z, w, 1);
      hits?.push({ box: { x: b.x + pad, y: mid - 8 * z, w, h: 17 * z }, kind: 'link', index: 0, value: col.type === 'email' ? 'mailto:' + text : col.type === 'phone' ? 'tel:' + text : /^[a-z]+:/i.test(text) ? text : 'https://' + text }); return true;
    }
    case 'button': {
      const lab = col.options?.buttonLabel ?? 'Open', w = Math.min(b.w - pad * 2, measure(font, lab) + 20 * z), h = Math.min(20 * z, b.h - 3), x = b.x + (b.w - w) / 2, y = mid - h / 2;
      rr(c, x, y, w, h, 4 * z); c.fillStyle = t.accent; c.fill(); c.fillStyle = t.onAccent ?? '#fff'; c.font = font; c.textAlign = 'center'; c.textBaseline = 'middle'; c.fillText(ellipsis(font, lab, w - 8), x + w / 2, mid + 0.5);
      hits?.push({ box: { x, y, w, h }, kind: 'button', index: 0 }); return true;
    }
    case 'barcode': {
      if (!text) return true;
      const bars = code39(text), bh = b.h > 30 * z ? b.h - 18 * z : b.h - 6 * z; const u = Math.max(0.6, Math.min(1.6 * z, (b.w - pad * 2) / bars.length));
      c.fillStyle = t.fg; for (let i = 0; i < bars.length; i++) if (bars[i] === '1') c.fillRect(b.x + pad + i * u, b.y + 3 * z, u + 0.15, bh);
      if (b.h > 30 * z) { c.font = `${9 * z}px ${t.font}`; c.textAlign = 'left'; c.textBaseline = 'bottom'; c.fillText(ellipsis(c.font, text, b.w - pad * 2), b.x + pad, b.y + b.h - 2 * z); }
      return true;
    }
    default: return false;
  }
}
export function paintFiles(c: CanvasRenderingContext2D, files: Attachment[], b: Box, t: GridTheme, z: number, img: ImageCache, active: boolean, hits?: FieldHit[]): boolean {
  const pad = 3 * z, h = b.h - pad * 2; let x = b.x + pad;
  files.forEach((f, i) => {
    if (x > b.x + b.w - 8) return;
    const pic = f.type.startsWith('image/') ? img.get(f.thumbnail ?? f.url) : f.thumbnail ? img.get(f.thumbnail) : null;
    const w = pic ? Math.max(h * 0.6, Math.min(h * 1.8, (pic.naturalWidth / pic.naturalHeight) * h)) : h * 0.85;
    c.save(); rr(c, x, b.y + pad, w, h, 2.5 * z); c.clip();
    if (pic) { const k = Math.max(w / pic.naturalWidth, h / pic.naturalHeight), iw = pic.naturalWidth * k, ih = pic.naturalHeight * k; c.drawImage(pic, x + (w - iw) / 2, b.y + pad + (h - ih) / 2, iw, ih); }
    else { const q = fileBadge(f); c.fillStyle = q.color; c.fillRect(x, b.y + pad, w, h); c.fillStyle = '#fff'; const fs = Math.min(9 * z, h * 0.42); c.font = `700 ${fs}px ${t.font}`; c.textAlign = 'center'; c.textBaseline = 'middle'; c.fillText(q.label, x + w / 2, b.y + b.h / 2 + 0.5); }
    c.restore();
    rr(c, x + 0.5, b.y + pad + 0.5, w - 1, h - 1, 2.5 * z); c.strokeStyle = t.dark ? 'rgba(255,255,255,.15)' : 'rgba(0,0,0,.14)'; c.lineWidth = 1; c.stroke();
    hits?.push({ box: { x, y: b.y + pad, w, h }, kind: 'file', index: i }); x += w + 4 * z;
  });
  if (active && x + 20 * z < b.x + b.w) {
    const s = Math.min(18 * z, h), y = b.y + (b.h - s) / 2; rr(c, x + 0.5, y + 0.5, s, s, 3 * z); c.fillStyle = t.dark ? '#363b40' : '#eceff1'; c.fill();
    c.strokeStyle = t.muted; c.lineWidth = 1.5; c.beginPath(); c.moveTo(x + s / 2, y + s * 0.27); c.lineTo(x + s / 2, y + s * 0.77); c.moveTo(x + s * 0.27, y + s / 2 + 0.5); c.lineTo(x + s * 0.77, y + s / 2 + 0.5); c.stroke();
    hits?.push({ box: { x, y, w: s, h: s }, kind: 'addFile', index: 0 });
  }
  return true;
}
const C39: Record<string, string> = { '0': 'nnnwwnwnn', '1': 'wnnwnnnnw', '2': 'nnwwnnnnw', '3': 'wnwwnnnnn', '4': 'nnnwwnnnw', '5': 'wnnwwnnnn', '6': 'nnwwwnnnn', '7': 'nnnwnnwnw', '8': 'wnnwnnwnn', '9': 'nnwwnnwnn', A: 'wnnnnwnnw', B: 'nnwnnwnnw', C: 'wnwnnwnnn', D: 'nnnnwwnnw', E: 'wnnnwwnnn', F: 'nnwnwwnnn', G: 'nnnnnwwnw', H: 'wnnnnwwnn', I: 'nnwnnwwnn', J: 'nnnnwwwnn', K: 'wnnnnnnww', L: 'nnwnnnnww', M: 'wnwnnnnwn', N: 'nnnnwnnww', O: 'wnnnwnnwn', P: 'nnwnwnnwn', Q: 'nnnnnnwww', R: 'wnnnnnwwn', S: 'nnwnnnwwn', T: 'nnnnwnwwn', U: 'wwnnnnnnw', V: 'nwwnnnnnw', W: 'wwwnnnnnn', X: 'nwnnwnnnw', Y: 'wwnnwnnnn', Z: 'nwwnwnnnn', '-': 'nwnnnnwnw', '.': 'wwnnnnwnn', ' ': 'nwwnnnwnn', '*': 'nwnnwnwnn', $: 'nwnwnwnnn', '/': 'nwnwnnnwn', '+': 'nwnnnwnwn', '%': 'nnnwnwnwn' };
/** Code 39 modules as a string of 0/1. */
export function code39(s: string): string { return [...`*${s.toUpperCase().replace(/[^0-9A-Z\-. $/+%]/g, '-')}*`].map((ch) => [...C39[ch]].map((k, i) => (i % 2 ? '0' : '1').repeat(k === 'w' ? 3 : 1)).join('')).join('0'); }
