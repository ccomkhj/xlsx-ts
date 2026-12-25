import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
// @ts-expect-error a plain script without types
import { migrate } from '../../bin/from-ag-grid.mjs';

describe('moving from AG Grid', () => {
  it('imports, theme, modules and refs', () => {
    expect(migrate(`"use client";
import "ag-grid-community/styles/ag-grid.css";
import type { ColDef, GridApi } from "ag-grid-community";
import { ClipboardModule, themeQuartz } from "ag-grid-community";
import { AgGridReact, type AgGridReactProps } from "ag-grid-react";
import { useRef } from "react";

const MODULES = [ClipboardModule];

const theme = themeQuartz.withParams({
  fontSize: 12,
});
export const Grid = (props: AgGridReactProps<Row>) => {
  const ref = useRef<AgGridReact<Row>>(null);
  return <AgGridReact<Row> ref={ref} theme={theme} modules={MODULES} {...props} />;
};
`)).toEqual({ look: [], code: `"use client";
import {
  DataGrid,
  type ColDef,
  type DataGridProps,
  type DataGridRef,
  type GridApi,
  type GridTheme,
} from "@ccomkhj/xlsx-ts/grid";
import { useRef } from "react";

const theme: GridTheme = {
  fontSize: 12,
};
export const Grid = (props: DataGridProps<Row>) => {
  const ref = useRef<DataGridRef<Row>>(null);
  return <DataGrid<Row> ref={ref} theme={theme} {...props} />;
};
` });
  });
  it('files without AG Grid and files that need what is missing stay as they are', () => {
    expect(migrate('import { x } from "y";')).toBeNull(); expect(migrate('import { AgGridReact } from "ag-grid-react";\n<AgGridReact rowModelType="serverSide" />')).toEqual({ blocked: ['another row model than client-side'] });
  });
  it('says what a person must look at', () => { expect(migrate('import type { GridApi } from "ag-grid-community";\nconst b = api.getDataAsExcel() as Blob; const c = "[&_.ag-cell]:p-0";\n').look).toEqual(["it styles or finds AG Grid class names (.ag-…)", 'getDataAsExcel now returns a promise']); });
  it('runs as a command through a link, as npm installs it', () => {
    const d = mkdtempSync(join(tmpdir(), 'from-ag-')), f = join(d, 'a.ts'), link = join(d, 'xlsx-ts-from-ag-grid'); symlinkSync(join(process.cwd(), 'bin/from-ag-grid.mjs'), link); writeFileSync(f, 'import type { ColDef } from "ag-grid-community";\n');
    expect(execFileSync('node', [link, '--dry', d]).toString()).toContain('Would move 1 file,'); expect(readFileSync(f, 'utf8')).toContain('ag-grid-community'); execFileSync('node', [link, d]); expect(readFileSync(f, 'utf8')).toBe('import type { ColDef } from "@ccomkhj/xlsx-ts/grid";\n');
  });
});
