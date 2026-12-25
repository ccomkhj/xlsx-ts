/**
 * The drawing context of a canvas. Test environments such as jsdom and happy-dom have none; there everything drawn goes nowhere and text gets a plausible width,
 * so that a page with a spreadsheet can still be rendered and queried in tests.
 */
export function canvas2d(c: HTMLCanvasElement, o?: CanvasRenderingContext2DSettings): CanvasRenderingContext2D {
  let x: CanvasRenderingContext2D | null = null; try { x = c.getContext('2d', o); } catch { /* jsdom throws */ } if (x) return x;
  const nothing = { addColorStop() {}, setTransform() {} }, to: Record<PropertyKey, any> = { canvas: c, measureText: (t: string) => ({ width: t.length * 7, actualBoundingBoxAscent: 9, actualBoundingBoxDescent: 3, fontBoundingBoxAscent: 11, fontBoundingBoxDescent: 3 }), getImageData: (_x: number, _y: number, w: number, h: number) => ({ width: w, height: h, data: new Uint8ClampedArray(w * h * 4).fill(255) }) };
  return new Proxy(to, { get: (t, k) => (k in t ? t[k] : () => nothing), set: (t, k, v) => { t[k] = v; return true; } }) as unknown as CanvasRenderingContext2D;
}
