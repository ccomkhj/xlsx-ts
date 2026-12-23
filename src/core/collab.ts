import type { Range } from './address.js';
import { applyChange, checkChange, encode, splicesOf, transform, type Change, type Splice } from './change.js';
import { fromJSON, toJSON, type WorkbookJSON } from './io/json.js';
import { isPeer } from './shape.js';
import { Workbook, type ChangeEvent, type HistoryEntry, type Op } from './workbook.js';

/** One edit, or several made while waiting for the server. `base` is the last sequence number its author had seen. */
interface Edit { client: string; n: number; base: number; changes: Change[] }
export interface Peer { id: string; name: string; color: string; sheet?: number; ranges?: Range[] }
type ToHost = { t: 'hello'; peer: Peer; /** Proves that a returning client is the same one. */ key: string; seq: number; doc?: string } | ({ t: 'edit' } & Edit) | { t: 'at'; peer: Peer };
type ToClient = { t: 'doc'; doc: string; seq: number; json: WorkbookJSON; last: number } | { t: 'log'; seq: number; edits: Edit[] } | ({ t: 'edit'; seq: number } & Edit) | { t: 'at'; peer: Peer } | { t: 'peers'; peers: Peer[] } | { t: 'left'; id: string } | { t: 'refused'; n: number; message: string } | { t: 'taken' };
interface Logged { seq: number; client: string; splices: Splice[] }

/** Put an edit after everything that was accepted since its author last looked. */
function settle(e: Edit, log: Logged[]): Change[] {
  let l = log.filter((x) => x.seq > e.base && x.client !== e.client).flatMap((x) => x.splices); const out: Change[] = [];
  for (const c of e.changes) { const [a, b] = transform(c, l); out.push(a); l = b; } return out;
}
const COLORS = ['#c2410c', '#1d4ed8', '#7e22ce', '#0f766e', '#be185d', '#4d7c0f', '#b45309', '#0369a1'];

const secret = () => Array.from(crypto.getRandomValues(new Uint8Array(9)), (b) => b.toString(36).padStart(2, '0')).join('');

export interface CollabOptions { name?: string; color?: string; /** Deliver a message to the host. */ send: (message: string) => void }
/**
 * Keeps a workbook in step with other people's copies. Edits show at once and are reordered when the host accepts someone else's first.
 * Connect it to a `CollabHost` over any ordered channel: call `open()` when connected, `receive()` for each message, `close()` when the connection drops.
 */
export class Collab {
  readonly peer: Peer; peers: Peer[] = []; status: 'offline' | 'connecting' | 'online' = 'offline';
  private seq = 0; private doc: string | undefined; private n = 0; private sent: Edit | null = null; private log: Logged[] = [];
  private pending: { change: Change; ops: Op[]; n: number }[] = []; private busy = false; private off: () => void; private subs = new Set<() => void>(); private wanted = false; private timer: any = null;
  private key = secret();
  constructor(readonly workbook: Workbook, private o: CollabOptions) {
    const id = secret();
    this.peer = { id, name: o.name ?? (workbook.user || 'Guest'), color: o.color ?? COLORS[parseInt(id.slice(0, 4), 36) % COLORS.length] };
    this.off = workbook.on('change', (e) => this.local(e)); this.seed(); workbook.shared = true;
  }
  private seed() { this.workbook.seedSheetIds(1e6 + Math.floor(Math.random() * 2 ** 44) * 256); }
  /** Edits not yet confirmed by the host. */ get unsaved() { return this.pending.length > 0; }
  subscribe = (f: () => void) => { this.subs.add(f); return () => { this.subs.delete(f); }; };
  private tell() { for (const f of this.subs) f(); }
  private post(m: ToHost) { this.o.send(JSON.stringify(m)); }
  open() { this.status = 'connecting'; this.post({ t: 'hello', peer: this.peer, key: this.key, seq: this.seq, doc: this.doc }); this.tell(); }
  close() { this.status = 'offline'; this.peers = []; this.tell(); }
  dispose() { this.off(); this.workbook.shared = false; clearTimeout(this.timer); this.subs.clear(); }
  /** Show others where you are. Sent at most every 60 ms. */
  select(sheet: number, ranges: Range[]) {
    this.peer.sheet = sheet; this.peer.ranges = ranges; this.wanted = true; if (this.timer) return;
    const go = () => { this.timer = null; if (!this.wanted) return; this.wanted = false; if (this.status === 'online') this.post({ t: 'at', peer: this.peer }); this.timer = setTimeout(go, 60); }; go();
  }
  private local(e: ChangeEvent) {
    if (this.busy || e.source === 'load' || e.source === 'remote' || !e.ops.length) return;
    const change = encode(this.workbook, e.ops); this.pending.push({ change, ops: e.ops.slice(), n: 0 }); this.flush(); this.tell();
  }
  /** One edit is in flight at a time, so its base is always exact. */
  private flush() {
    if (this.sent || this.status !== 'online' || !this.pending.length) return; const n = ++this.n; for (const p of this.pending) p.n = n;
    this.sent = { client: this.peer.id, n, base: this.seq, changes: this.pending.map((p) => p.change) }; this.post({ t: 'edit', ...this.sent });
  }
  receive(message: string) {
    const m = JSON.parse(message) as ToClient;
    switch (m.t) {
      case 'doc': {
        // edits made offline are kept and sent again on top, unless the host already has them
        const keep = this.pending.filter((p) => !(this.sent && p.n === this.sent.n && m.last >= this.sent.n)); this.busy = true; const wb = this.workbook;
        try {
          fromJSON(m.json, wb); this.seed(); this.doc = m.doc; this.seq = m.seq; this.log = []; this.sent = null; this.pending = [];
          for (const k of keep) { const ops = wb.capture(() => applyChange(wb, k.change)); if (ops.length) { wb.announce(ops, 'Edit', 'remote'); this.pending.push({ change: encode(wb, ops), ops, n: 0 }); } }
        } finally { this.busy = false; }
        this.online(); break;
      }
      case 'log': { for (const [i, e] of m.edits.entries()) this.take(m.seq - m.edits.length + 1 + i, e); if (this.sent) { this.sent = { client: this.peer.id, n: this.sent.n, base: this.seq, changes: this.pending.filter((p) => p.n === this.sent!.n).map((p) => p.change) }; this.status = 'online'; this.post({ t: 'edit', ...this.sent }); } this.online(); break; }
      case 'edit': this.take(m.seq, m); this.flush(); this.tell(); break;
      case 'taken': (this.peer as { id: string }).id = secret(); this.key = secret(); this.doc = undefined; this.open(); break;
      case 'refused': this.sent = null; this.pending = this.pending.filter((p) => p.n !== m.n); this.doc = undefined; this.open(); break;
      case 'peers': this.peers = m.peers.filter((p) => p.id !== this.peer.id); this.tell(); break;
      case 'at': if (m.peer.id !== this.peer.id) { this.peers = [...this.peers.filter((p) => p.id !== m.peer.id), m.peer]; this.tell(); } break;
      case 'left': this.peers = this.peers.filter((p) => p.id !== m.id); this.tell();
    }
  }
  private online() { this.status = 'online'; if (this.peer.ranges) this.post({ t: 'at', peer: this.peer }); this.flush(); this.tell(); }
  private take(seq: number, e: Edit) {
    if (seq <= this.seq) return; if (seq !== this.seq + 1) { this.doc = undefined; this.open(); return; } // missed something: start over from a full copy
    const mine = e.client === this.peer.id, changes = settle(e, this.log); this.seq = seq; this.log.push({ seq, client: e.client, splices: changes.flatMap(splicesOf) });
    if (this.log.length > 2000) this.log.splice(0, 1000);
    if (mine) { if (this.sent?.n === e.n) this.sent = null; this.pending = this.pending.filter((p) => p.n !== e.n); return; }
    const wb = this.workbook, wait = this.pending; let l = changes.flatMap(splicesOf);
    for (const p of wait) { const [a, b] = transform(p.change, l); p.change = a; l = b; } // l: the new splices as they look from here
    this.history(l); this.busy = true;
    try {
      for (const p of wait.slice().reverse()) wb.rollback(p.ops);
      const ops: Op[] = []; for (const c of changes) ops.push(...wb.capture(() => applyChange(wb, c)));
      for (const p of wait) p.ops = wb.capture(() => applyChange(wb, p.change));
      for (const s of l) ops.push({ t: 'splice', sheet: s[0], axis: s[1], at: s[2], n: s[3] });
      wb.announce(ops.filter((o, i) => o.t !== 'splice' || i >= ops.length - l.length), 'Edit by ' + (this.peers.find((p) => p.id === e.client)?.name ?? 'someone else'), 'remote');
    } finally { this.busy = false; }
  }
  /** Rewrite undo steps so they only take back their own changes, at the place they are now. */
  private history(l: Splice[]) {
    const wb = this.workbook; let k = l;
    for (const h of wb.undoStack.slice().reverse()) k = this.step(h, true, k); k = l;
    for (const h of wb.redoStack.slice().reverse()) k = this.step(h, false, k);
  }
  private steps = new WeakMap<HistoryEntry, { ops: Op[]; len: number; c: Change }>();
  private step(h: HistoryEntry, undo: boolean, l: Splice[]): Splice[] {
    const wb = this.workbook, known = this.steps.get(h), c0 = (h.undoWith || h.redoWith) && known && known.ops === h.ops && known.len === h.ops.length ? known.c : encode(wb, h.ops, undo, false), [c, k] = transform(c0, l);
    this.steps.set(h, { ops: h.ops, len: h.ops.length, c }); const run = () => applyChange(wb, c); if (undo) h.undoWith = run; else h.redoWith = run; return k;
  }
}

interface Link<User> { send: (m: string) => void; user?: User; peer?: Peer }
/** Orders edits and keeps the authoritative workbook. Runs anywhere, e.g. in a WebSocket server: one host per document. */
export class CollabHost<User = any> {
  readonly workbook: Workbook; seq = 0; private doc = Math.random().toString(36).slice(2); private log: Logged[] = []; private recent: { seq: number; e: Edit }[] = []; private links = new Map<object, Link<User>>(); private known = new Map<string, { key: string; n: number }>();
  /** `onChange` is called after every accepted edit; save `toJSON(host.workbook)` there (debounced). */
  constructor(doc: Workbook | WorkbookJSON = new Workbook(), private o: { onChange?: (host: CollabHost) => void; /** Return false to refuse edits, e.g. for viewers. Decide by `user`, which you pass to `connect`; what is in `peer` was chosen by the client. */ allow?: (user: User | undefined, peer: Peer) => boolean } = {}) { this.workbook = doc instanceof Workbook ? doc : fromJSON(doc); }
  get peers(): Peer[] { return [...this.links.values()].flatMap((l) => (l.peer ? [l.peer] : [])); }
  /** Attach a connection. Pass each incoming message to `receive`; call `close` when it ends. `user` is who you authenticated; a `name` in it is the one others see. */
  connect(send: (message: string) => void, user?: User): { receive: (message: string) => void; close: () => void } {
    const me: Link<User> = { send, user }; this.links.set(me, me);
    return { receive: (m) => this.receive(me, m), close: () => { this.links.delete(me); if (me.peer) this.all({ t: 'left', id: me.peer.id }); } };
  }
  private all(m: ToClient, but?: object) { const s = JSON.stringify(m); for (const [k, l] of this.links) if (k !== but && l.peer) l.send(s); }
  private named(p: Peer, me: Link<User>): Peer { const n = (me.user as { name?: unknown } | undefined)?.name; return { id: p.id, name: typeof n === 'string' ? n : p.name, color: p.color, sheet: p.sheet, ranges: p.ranges }; }
  /** Messages that aren't understood are ignored: anyone may be at the other end. */
  private receive(me: Link<User>, text: string) {
    let m: ToHost; try { m = JSON.parse(text); } catch { return; } if (!m || typeof m !== 'object') return; const reply = (x: ToClient) => me.send(JSON.stringify(x));
    if (m.t === 'hello') {
      if (!isPeer(m.peer) || typeof m.key !== 'string' || m.key.length < 8 || (me.peer && me.peer.id !== m.peer.id)) return; const seen = this.known.get(m.peer.id); if (seen && seen.key !== m.key) { reply({ t: 'taken' }); return; } if (!seen) this.known.set(m.peer.id, { key: m.key, n: 0 });
      if (this.known.size > 20000) { const on = new Set(this.peers.map((p) => p.id)); for (const id of this.known.keys()) { if (this.known.size <= 10000) break; if (!on.has(id) && id !== m.peer.id) this.known.delete(id); } }
      me.peer = this.named(m.peer, me); const from = this.recent[0]?.seq ?? this.seq + 1;
      if (m.doc === this.doc && m.seq >= from - 1 && m.seq <= this.seq) reply({ t: 'log', seq: this.seq, edits: this.recent.filter((x) => x.seq > m.seq).map((x) => x.e) }); else reply({ t: 'doc', doc: this.doc, seq: this.seq, json: toJSON(this.workbook), last: seen?.n ?? 0 });
      this.all({ t: 'peers', peers: this.peers }); return;
    }
    if (!me.peer) return; if (m.t === 'at') { if (!isPeer(m.peer)) return; me.peer = this.named({ ...m.peer, id: me.peer.id }, me); this.all({ t: 'at', peer: me.peer }, me); return; }
    const mine = this.known.get(me.peer.id); if (m.t !== 'edit' || m.client !== me.peer.id || !mine || !Number.isSafeInteger(m.n) || mine.n >= m.n) return; // a repeat after reconnecting
    const e: Edit = { client: m.client, n: m.n, base: m.base, changes: m.changes }, wb = this.workbook;
    if (this.o.allow && !this.o.allow(me.user, me.peer)) { reply({ t: 'refused', n: m.n, message: 'You can only view this workbook.' }); return; }
    if (!Number.isInteger(e.base) || e.base > this.seq || (this.log.length && e.base < this.log[0].seq - 1)) { reply({ t: 'refused', n: m.n, message: 'This edit is too old.' }); return; }
    let done: Change[]; const ops: Op[] = []; try { if (!Array.isArray(e.changes)) throw new Error('The edit is damaged.'); e.changes.forEach(checkChange); done = settle(e, this.log); for (const c of done) ops.push(...wb.capture(() => applyChange(wb, c))); } catch (x) { if (ops.length) wb.rollback(ops); reply({ t: 'refused', n: m.n, message: x instanceof Error ? x.message : 'The edit could not be applied.' }); return; }
    const seq = ++this.seq; mine.n = e.n; this.log.push({ seq, client: e.client, splices: done.flatMap(splicesOf) }); this.recent.push({ seq, e }); if (this.log.length > 2000) { this.log.splice(0, 1000); this.recent.splice(0, 1000); }
    wb.announce(ops, 'Edit', 'remote'); this.all({ t: 'edit', seq, ...e }); this.o.onChange?.(this);
  }
}

/** Connect a workbook to a host over WebSocket, reconnecting when the connection drops. */
export function connectCollab(workbook: Workbook, url: string, o: { name?: string; color?: string; protocols?: string | string[] } = {}): Collab & { disconnect(): void } {
  let ws: WebSocket | null = null, wait = 500, on = true; const c = new Collab(workbook, { ...o, send: (m) => { if (ws?.readyState === 1) ws.send(m); } }) as Collab & { disconnect(): void };
  const start = () => { if (!on) return; ws = new WebSocket(url, o.protocols); ws.onopen = () => { wait = 500; c.open(); }; ws.onmessage = (e) => c.receive(String(e.data)); ws.onclose = () => { c.close(); if (on) setTimeout(start, (wait = Math.min(wait * 1.7, 15000))); }; };
  c.disconnect = () => { on = false; ws?.close(); c.dispose(); }; start(); return c;
}
