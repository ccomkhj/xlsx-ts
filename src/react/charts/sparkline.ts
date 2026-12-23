import type { Sparkline } from '../../core/model.js';

const COLOR = '#257de0', NEG = '#e5484d';
/** Draw a sparkline into a cell rectangle. Nulls are gaps. */
export function drawSparkline(ctx: CanvasRenderingContext2D, spark: Sparkline, values: (number | null)[], x: number, y: number, w: number, h: number): void {
  const nums = values.filter((v): v is number => v !== null && Number.isFinite(v)), n = values.length;
  if (!nums.length || w < 4 || h < 4) return;
  const color = spark.color ?? COLOR, neg = spark.negativeColor ?? NEG;
  let lo = Infinity, hi = -Infinity;
  for (const v of nums) { if (v < lo) lo = v; if (v > hi) hi = v; }
  const first = values.findIndex((v) => v !== null), last = n - 1 - [...values].reverse().findIndex((v) => v !== null);
  const special = (i: number, v: number) => (spark.high && v === hi) || (spark.low && v === lo) || (spark.first && i === first) || (spark.last && i === last) || (spark.negative && v < 0);
  ctx.save();
  if (spark.type === 'line') {
    const dots = spark.markers || spark.high || spark.low || spark.first || spark.last || spark.negative, r = Math.min(2.5, h / 8), pad = dots ? r + 1.5 : 1.5;
    const X = (i: number) => x + pad + (n > 1 ? i / (n - 1) : 0.5) * (w - 2 * pad), Y = (v: number) => (hi === lo ? y + h / 2 : y + h - pad - ((v - lo) / (hi - lo)) * (h - 2 * pad));
    if (lo < 0 && hi > 0) { ctx.globalAlpha = 0.3; ctx.strokeStyle = color; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(x + pad, Y(0)); ctx.lineTo(x + w - pad, Y(0)); ctx.stroke(); ctx.globalAlpha = 1; }
    ctx.strokeStyle = color; ctx.lineWidth = 1.5; ctx.lineJoin = 'round'; ctx.lineCap = 'round';
    ctx.beginPath();
    // more points than pixels: draw the low-high span of each pixel column
    const per = n / Math.max(1, w * 2);
    let pen = false;
    for (let i = 0; i < n;) {
      const e = per > 1 ? Math.min(n, Math.max(i + 1, Math.floor((Math.floor(i / per) + 1) * per))) : i + 1;
      let a: number | null = null, b: number | null = null, at = i;
      for (let k = i; k < e; k++) { const v = values[k]; if (v !== null) { if (a === null || v < a) a = v; if (b === null || v > b) { b = v; at = k; } } }
      if (a === null) pen = false;
      else { if (pen) ctx.lineTo(X(at), Y(b!)); else { ctx.moveTo(X(at), Y(b!)); if (i + 1 >= n || values[i + 1] === null) ctx.lineTo(X(at) + 0.01, Y(b!)); } if (a !== b) ctx.lineTo(X(at), Y(a)); pen = true; }
      i = e;
    }
    ctx.stroke();
    if (dots) for (let i = 0; i < n; i++) {
      const v = values[i]; if (v === null) continue;
      const sp = special(i, v);
      if (!sp && !(spark.markers && n * (r * 2 + 1) < w)) continue;
      ctx.fillStyle = sp && ((spark.negative && v < 0) || (spark.low && v === lo)) ? neg : color;
      ctx.beginPath(); ctx.arc(X(i), Y(v), sp ? r : r * 0.8, 0, Math.PI * 2); ctx.fill();
    }
  } else {
    const win = spark.type === 'winLoss', slot = w / n, gap = slot > 4 ? Math.min(2, slot * 0.2) : slot > 2 ? 0.5 : 0;
    const top = win ? 1 : Math.max(0, hi), bot = win ? -1 : Math.min(0, lo), span = top - bot || 1, Y = (v: number) => y + 1 + ((top - v) / span) * (h - 2), zero = Y(0);
    for (let i = 0; i < n; i++) {
      const v = values[i]; if (v === null || (win && v === 0)) continue;
      const u = win ? Math.sign(v) * 0.92 : v, a = Y(u);
      ctx.fillStyle = v < 0 ? neg : color;
      ctx.globalAlpha = (spark.high || spark.low || spark.first || spark.last) && !special(i, v) ? 0.45 : 1;
      const t = Math.min(a, zero), hh = Math.max(1, Math.abs(a - zero));
      ctx.fillRect(x + i * slot + gap / 2, v < 0 ? t : t + Math.min(0, Math.abs(a - zero) - hh), Math.max(0.5, slot - gap), hh);
    }
  }
  ctx.restore();
}
