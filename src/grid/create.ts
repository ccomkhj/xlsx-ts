import { createElement } from 'react';
import { createRoot } from 'react-dom/client';
import { GridCore } from './core.js';
import { GridSurface, type DataGridProps } from './DataGrid.js';
import type { GridApi } from './types.js';

/** A grid outside React. The API works at once; what is on the page follows. */
export function createGrid<Row = any>(element: HTMLElement, { theme, className, style, nonce, ...options }: DataGridProps<Row>): GridApi<Row> {
  const g = new GridCore(options, false), root = createRoot(element); root.render(createElement(GridSurface, { g, look: { theme, className, style, nonce } })); const end = g.api.destroy;
  g.api.destroy = () => { if (g.dead) return; end(); queueMicrotask(() => root.unmount()); }; g.start(); return g.api as GridApi<Row>;
}
