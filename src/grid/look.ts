import type { Col } from './columns.js';
import type { GridCore } from './core.js';
import type { RowNode } from './rows.js';
import type { CellClass, CellClassParams } from './types.js';

/** Class names from a string or a list of them. */
export const words = (c: CellClass): string[] => (!c ? [] : (Array.isArray(c) ? c : [c]).flatMap((x) => (x ? x.split(/\s+/) : [])).filter(Boolean));
export const cellParams = (g: GridCore, n: RowNode, c: Col, value: any): CellClassParams => ({ ...g.common(), value, data: n.data, node: n, rowIndex: n.rowIndex ?? 0, column: c, colDef: c.def });
/** The classes a column gives a cell. */
export function classesOf(g: GridCore, n: RowNode, c: Col, value: any): string[] {
  const { cellClass, cellClassRules } = c.def; if (!cellClass && !cellClassRules) return []; const p = cellParams(g, n, c, value), out = words(typeof cellClass === 'function' ? cellClass(p) : cellClass); if (cellClassRules) for (const k in cellClassRules) if (cellClassRules[k](p)) out.push(...words(k)); return out;
}
