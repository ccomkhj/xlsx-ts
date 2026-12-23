export type HAlign = 'general' | 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
export type VAlign = 'top' | 'middle' | 'bottom';
export type BorderStyle = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double' | 'hair' | 'mediumDashed' | 'dashDot' | 'mediumDashDot' | 'dashDotDot' | 'mediumDashDotDot' | 'slantDashDot';
export interface Border { style: BorderStyle; color?: string }

/** Cell formatting. All fields optional; colours are `#rrggbb` or `theme:<n>[:tint]`. */
export interface Style {
  /** Number format code, e.g. `#,##0.00`. Undefined means General. */
  nf?: string;
  font?: string; size?: number; bold?: boolean; italic?: boolean;
  underline?: boolean | 'double'; strike?: boolean; color?: string; vertAlign?: 'super' | 'sub';
  /** Fill colour. */
  bg?: string;
  /** Non-solid fill pattern (OOXML patternType) and its foreground colour. */
  pattern?: string; patternColor?: string;
  align?: HAlign; valign?: VAlign; wrap?: boolean; shrink?: boolean; indent?: number;
  /** Text rotation in degrees, -90..90; 255 = stacked. */
  rotate?: number;
  bt?: Border; br?: Border; bb?: Border; bl?: Border;
  /** Diagonals: down = top-left to bottom-right. */
  dd?: Border; du?: Border;
  /** Protection. Cells are locked unless `locked === false`, as in Excel. */
  locked?: boolean; hiddenFormula?: boolean;
}
export type StylePatch = { [K in keyof Style]?: Style[K] | null };

const KEYS: (keyof Style)[] = ['nf', 'font', 'size', 'bold', 'italic', 'underline', 'strike', 'color', 'vertAlign', 'bg', 'pattern', 'patternColor',
  'align', 'valign', 'wrap', 'shrink', 'indent', 'rotate', 'bt', 'br', 'bb', 'bl', 'dd', 'du', 'locked', 'hiddenFormula'];

/** Append-only interned style table. Index 0 is always the empty (default) style. */
export class StyleTable {
  readonly list: Style[] = [{}];
  private index = new Map<string, number>([['', 0]]);
  private patchCache = new Map<string, Map<number, number>>();

  private keyOf(s: Style): string {
    let k = '';
    for (let i = 0; i < KEYS.length; i++) {
      const v = s[KEYS[i]] as any;
      if (v === undefined || v === null || v === false && KEYS[i] !== 'locked' || v === '') continue;
      k += i + '=' + (typeof v === 'object' ? v.style + '/' + (v.color ?? '') : v) + ';';
    }
    return k;
  }
  intern(s: Style): number {
    const k = this.keyOf(s);
    let i = this.index.get(k);
    if (i === undefined) {
      const clean: any = {};
      for (const key of KEYS) { const v = s[key] as any; if (v !== undefined && v !== null && v !== '' && !(v === false && key !== 'locked')) clean[key] = v; }
      i = this.list.length;
      this.list.push(Object.freeze(clean));
      this.index.set(k, i);
    }
    return i;
  }
  get(i: number | undefined): Style { return (i !== undefined && this.list[i]) || this.list[0]; }
  /** Apply a patch (null clears a field) on top of style `i`. */
  patch(i: number, p: StylePatch, patchKey = JSON.stringify(p)): number {
    let m = this.patchCache.get(patchKey);
    if (!m) this.patchCache.set(patchKey, (m = new Map()));
    let out = m.get(i);
    if (out === undefined) m.set(i, (out = this.intern({ ...this.get(i), ...(p as Style) })));
    return out;
  }
}
