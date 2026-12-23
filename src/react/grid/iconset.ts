import { star } from './fields.js';

const G = '#3fa45b', Y = '#f2b824', R = '#d9483b', GR = '#7d868f', B = '#4a7fd6', K = '#2c3136', LG = '#d5dade';
/** Draw a conditional-format icon; index 0 is the lowest band. */
export function drawIcon(c: CanvasRenderingContext2D, set: string, i: number, n: number, x: number, y: number, s: number) {
  c.save(); c.translate(x, y); c.scale(s / 16, s / 16); c.lineJoin = 'round'; c.lineCap = 'round';
  const rgy = n === 3 ? [R, Y, G][i] : n === 4 ? [R, '#ec8a3c', Y, G][i] : [R, '#ec8a3c', Y, '#93bf4e', G][i];
  const poly = (p: number[], fill: string) => { c.beginPath(); for (let k = 0; k < p.length; k += 2) c.lineTo(p[k], p[k + 1]); c.closePath(); c.fillStyle = fill; c.fill(); };
  const line = (p: number[], w = 2, col = '#fff') => { c.beginPath(); for (let k = 0; k < p.length; k += 2) c.lineTo(p[k], p[k + 1]); c.strokeStyle = col; c.lineWidth = w; c.stroke(); };
  const dot = (col: string, r = 6.5) => { c.beginPath(); c.arc(8, 8, r, 0, 7); c.fillStyle = col; c.fill(); };
  const check = () => line([4.8, 8.3, 7, 10.6, 11.3, 5.6]), cross = () => { line([5.4, 5.4, 10.6, 10.6]); line([10.6, 5.4, 5.4, 10.6]); }, bang = () => { line([8, 4.4, 8, 8.6]); line([8, 11.4, 8, 11.5]); };
  if (/Arrows/.test(set)) { const a = n === 3 ? [90, 0, -90][i] : n === 4 ? [90, 45, -45, -90][i] : [90, 45, 0, -45, -90][i]; c.translate(8, 8); c.rotate((a * Math.PI) / 180); c.translate(-8, -8); poly([2, 6, 8, 6, 8, 2, 14.5, 8, 8, 14, 8, 10, 2, 10], /Gray/.test(set) ? GR : rgy); }
  else if (set === '3Triangles') { if (i === 0) poly([2, 4, 14, 4, 8, 13], R); else if (i === 1) poly([2, 6.2, 14, 6.2, 14, 9.8, 2, 9.8], Y); else poly([2, 12, 14, 12, 8, 3], G); }
  else if (set === '3Signs') { if (i === 0) { poly([8, 1.2, 14.8, 8, 8, 14.8, 1.2, 8], R); } else if (i === 1) { poly([8, 1.5, 15, 14, 1, 14], Y); bangDark(); } else dot(G); }
  else if (set === '3Symbols') { dot(rgy, 7); [cross, bang, check][i](); }
  else if (set === '3Symbols2') { if (i === 0) { line([4, 4, 12, 12], 2.6, R); line([12, 4, 4, 12], 2.6, R); } else if (i === 1) { line([8, 3, 8, 9], 2.8, Y); line([8, 13, 8, 13.1], 3, Y); } else line([3, 8.5, 6.6, 12, 13, 4], 2.6, G); }
  else if (set === '3Flags') { line([4, 2, 4, 14.5], 1.6, GR); poly([4.8, 2, 13.5, 5, 4.8, 8.4], rgy); }
  else if (set === '3Stars') { star(c, 8, 8.4, 7); c.fillStyle = LG; c.fill(); if (i) { c.save(); if (i === 1) { c.beginPath(); c.rect(0, 0, 8, 16); c.clip(); } star(c, 8, 8.4, 7); c.fillStyle = Y; c.fill(); c.restore(); } }
  else if (/Rating/.test(set)) { const bars = n === 5 ? 4 : 4, on = n === 5 ? i : i + 1; for (let k = 0; k < bars; k++) { c.fillStyle = k < on ? B : LG; const h = 4 + k * 3.2; c.fillRect(1.5 + k * 3.5, 14.5 - h, 2.6, h); } }
  else if (set === '5Quarters') { dot('#fff', 6.5); c.strokeStyle = GR; c.lineWidth = 1; c.stroke(); if (i) { c.beginPath(); c.moveTo(8, 8); c.arc(8, 8, 6.5, -Math.PI / 2, -Math.PI / 2 + (i * Math.PI) / 2); c.closePath(); c.fillStyle = K; c.fill(); } }
  else if (set === '5Boxes') { for (let k = 0; k < 4; k++) { c.fillStyle = k < i ? B : LG; c.fillRect(k % 2 ? 8.5 : 2, k < 2 ? 8.5 : 2, 5.5, 5.5); } }
  else if (set === '4RedToBlack') dot([K, GR, '#e9a49c', R][i]);
  else if (set === '3TrafficLights2') { c.fillStyle = K; c.fillRect(1, 1, 14, 14); dot(rgy, 5.5); }
  else if (set === '4TrafficLights') dot([K, R, Y, G][i]);
  else dot(rgy);
  c.restore();
  function bangDark() { line([8, 5.8, 8, 9.6], 1.8, K); line([8, 12, 8, 12.1], 2, K); }
}
