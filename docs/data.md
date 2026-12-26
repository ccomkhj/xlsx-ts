# Data: records, files, attachments, tables

## Use it as a data grid

Pass `rows` and `columns` and handle `onRowsChange`. Records keep their shape: dates stay `Date` or ISO text, and fields without a column are left alone.

```tsx
'use client';
import { useState } from 'react';
import { Spreadsheet, type Column } from '@ccomkhj/xlsx-ts';

interface Item { id: number; name: string; price: number; qty: number; due: string }

const columns: Column<Item>[] = [
  { field: 'id', header: 'ID', width: 50, readOnly: true },
  { field: 'name', header: 'Name', width: 180 },
  { field: 'price', header: 'Price', type: 'currency', options: { symbol: '$' },
    validate: (v) => (typeof v === 'number' && v >= 0 ? null : 'Enter a price of 0 or more.') },
  { field: 'qty', header: 'Qty' },
  { field: 'total', header: 'Total', formula: '[@Price]*[@Qty]', format: '#,##0.00' },
  { field: 'due', header: 'Due', type: 'date' },
];

export function Items({ initial }: { initial: Item[] }) {
  const [rows, setRows] = useState(initial);
  return (
    <Spreadsheet<Item>
      rows={rows}
      columns={columns}
      getRowId={(r) => r.id}
      onRowsChange={(next, { added, updated, removed }) => {
        setRows(next);
        // save only what changed: added, updated, removed
      }}
      chrome="compact"
      height={480}
    />
  );
}
```

## Open and save files

`defaultValue` takes `.xlsx` bytes, a saved snapshot, a two-dimensional array, or named sheets. The ref gives you the workbook back.

```tsx
'use client';
import { useRef } from 'react';
import { Spreadsheet, toJSON, type SpreadsheetRef, type WorkbookJSON } from '@ccomkhj/xlsx-ts';

export function Editor({ saved }: { saved: WorkbookJSON }) {
  const sheet = useRef<SpreadsheetRef>(null);
  return (
    <Spreadsheet
      ref={sheet}
      defaultValue={saved}
      onSave={(wb) => fetch('/api/workbook', { method: 'PUT', body: JSON.stringify(toJSON(wb)) })}
      height="80vh"
    />
  );
}
```

Ctrl+S calls `onSave`. Without it, Ctrl+S downloads an `.xlsx`. The File menu opens and exports `.xlsx`, `.csv` and JSON.

| `SpreadsheetRef` | |
|---|---|
| `get('B4')`, `set('B4', '=B3*2')`, `set('A1', [[1, 2], [3, 4]])` | Read and write cells |
| `toXlsx()`, `toCsv()`, `toJSON()`, `load(data)` | Files and snapshots |
| `select('Sheet2!A1:C3')`, `focus()`, `undo()`, `redo()` | Drive the UI |
| `exec('insertChart', 'line')` | Run any ribbon command |
| `workbook`, `sheet`, `controller` | The engine and the UI state |

## Attachments

Files can go in any cell: drop them on the grid, paste them, or use Insert > Attach file. They are embedded as data URLs unless you store them yourself:

```tsx
'use client';
import { Spreadsheet } from '@ccomkhj/xlsx-ts';

export const WithUploads = () => (
  <Spreadsheet
    uploadFile={async (file) => {
      const res = await fetch('/api/upload?name=' + encodeURIComponent(file.name), { method: 'POST', body: file });
      return (await res.json()).url;
    }}
    maxFileSize={50 * 1024 * 1024}
  />
);
```

Set `uploadFile` in production. Embedded files travel inside every save and every collaboration message.

## Tables with fields and views

![The Projects table as a kanban board](images/board.png)

Select a range and press Ctrl+T (or Ctrl+L where the browser keeps Ctrl+T), then add fields and views from the Table tab. In code:

```ts
import { createTable, setViews, Workbook } from '@ccomkhj/xlsx-ts/core';

const wb = new Workbook(), s = wb.sheets[0];
wb.transact('Set up', () => {
  wb.setRange(s, 0, 0, [['Task', 'Status', 'Due'], ['Write brief', 'Doing', new Date(2026, 3, 2)], ['Review', 'Next', null]]);
  const t = createTable(s, { r1: 0, c1: 0, r2: 2, c2: 2 }, {
    header: true, name: 'Tasks',
    fields: { Status: { type: 'singleSelect', options: { options: [{ id: 'a', name: 'Next', color: '#cfe2ff' }, { id: 'b', name: 'Doing', color: '#fff3bf' }] } }, Due: { type: 'date' } },
  });
  setViews(s, t.id, [{ id: 'board', name: 'Board', type: 'kanban', stackBy: 'Status' }]);
});
```
