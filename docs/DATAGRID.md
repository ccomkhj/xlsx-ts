# The data grid

`DataGrid` shows records in rows: orders, order lines, products. It sorts, groups, pivots, selects, edits, copies and exports, and its cells are ordinary React components. Options, column definitions, events and API calls have the names that AG Grid uses, so code and knowledge carry over.

```tsx
'use client';
import { DataGrid, type ColDef } from '@ccomkhj/xlsx-ts/grid';

interface Line { id: string; product: string; ordered: number | null; price: number }

const columns: ColDef<Line>[] = [
  { field: 'product', pinned: 'left' },
  { field: 'ordered', editable: true, type: 'numericColumn', cellEditorParams: { min: 0, precision: 0 }, aggFunc: 'sum' },
  { field: 'price', valueFormatter: (p) => (p.value == null ? '' : `€${p.value.toFixed(2)}`) },
  { colId: 'total', valueGetter: (p) => (p.data ? (p.data.ordered ?? 0) * p.data.price : undefined), aggFunc: 'sum' },
];

export function Lines({ rows, save }: { rows: Line[]; save: (line: Line) => void }) {
  return (
    <div style={{ height: 480 }}>
      <DataGrid<Line>
        rowData={rows}
        columnDefs={columns}
        getRowId={(p) => p.data.id}
        cellSelection={{ handle: { mode: 'fill' } }}
        undoRedoCellEditing
        grandTotalRow="bottom"
        onCellValueChanged={(e) => save(e.data)}
      />
    </div>
  );
}
```

There is no stylesheet, module registration or license key. Give it a parent with a height, or set `domLayout="autoHeight"`.

## This or `<Spreadsheet>`?

| | `DataGrid` | `Spreadsheet` |
|---|---|---|
| Made for | records of your app | documents people build themselves |
| Cells | your React components | drawn on a canvas |
| Formulas, charts, number formats | no | yes |
| Grouping, pivoting, totals | by column | by PivotTable |
| Which cells can be edited | decided per cell | per column or protected range |

## Move from AG Grid

```bash
npx xlsx-ts-from-ag-grid --dry src/orders   # says what would change
npx xlsx-ts-from-ag-grid src/orders
npx tsc --noEmit                            # shows what is left
```

The command changes imports, `AgGridReact`, refs and `themeQuartz.withParams(…)`, and drops modules, license keys and stylesheets. A file that uses something the grid doesn't have stays as it is and is listed. Files can move one at a time: both grids work side by side.

What to change by hand:

- `api.getDataAsExcel()` returns a promise, because the Excel writer is loaded when it is first used.
- CSS and tests that look for `.ag-…` classes. The grid has `role="row"`, `role="gridcell"`, `row-id` and `col-id` to look for instead.

What works differently:

- **Records are not changed in place.** An edit gives the row a changed copy, which you get as `event.data`; the object you passed in stays as it was. Undoing an edit from outside therefore takes a new object for that record.
- **Copy and paste inside the grid carry values,** not the text on screen. Text from elsewhere is read the way the locale writes numbers and dates, and a cell with a list only takes what is in the list.
- **Rows don't slide** to their new place after sorting.

What it doesn't have: rows loaded from a server while scrolling, pagination, filter menus in headers (there is `quickFilterText` and external filters), tree data, master and detail, a side bar, charts, full-width rows, merged cells, dragging rows, editing a whole row at once.

## Good to know

- Pass `getRowId`. Selection, focus, open groups and undo then stay with their record when `rowData` is replaced.
- Settings written inline in JSX are compared by what they say, so they cost little. Keep functions such as `valueGetter` outside the component or in `useMemo` all the same.
- A new `doesExternalFilterPass` doesn't filter again by itself. Call `api.onFilterChanged()`.
- `theme` takes colours and sizes, also as CSS variables: `theme={{ accentColor: 'var(--primary)', fontSize: 12 }}`. Classes from `cellClass` win over the grid's own colours, Tailwind's included.
- `createGrid(element, options)` makes a grid without writing React.

## Speed

Measured against AG Grid 35 Enterprise with one real table: 14 columns, many of them with React cells, in a production build, in Chromium on a Mac with the CPU slowed four times. Median of five runs, in milliseconds, from the call until the grid stops changing; in brackets until the first frame. AG Grid ran with its default row animation, which is most of its waiting after the first frame.

| | AG Grid, 500 rows | `DataGrid`, 500 rows | AG Grid, 5,000 rows | `DataGrid`, 5,000 rows |
|---|---|---|---|---|
| Sort | 418 (28) | 23 | 442 (53) | 32 |
| Search, new text | 420 (27) | 23 | 477 (84) | 48 |
| Clear the search | 413 (19) | 17 | 435 (41) | 21 |
| Group | 824 (90) | 36 | 876 (134) | 92 |
| Ungroup | 379 (68) | 30 | 394 (83) | 80 |
| Select all | 25 | 19 | 37 | 22 |

Scrolling keeps 60 frames a second in both; the slowest 5% of frames take 19 ms or more in AG Grid and 18 ms here. The page holds 464 elements instead of about 1,050. The grid adds 46 kB with gzip to a page, and 136 kB more when someone first exports to Excel; the AG Grid modules for the same table are 428 kB.
