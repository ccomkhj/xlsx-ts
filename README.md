# xlsx-ts

A spreadsheet for React and Next.js that works the way Excel does, with the parts of Airtable that Excel lacks: typed fields, file attachments, linked records, and kanban, gallery, calendar, timeline and form views of the same table.

![Budget workbook with formulas, sparklines and a chart](docs/images/sheet.png)

```bash
npm install @ccomkhj/xlsx-ts
```

Until it is published on npm, install it from the repository instead; npm builds it while installing:

```bash
npm install github:ccomkhj/xlsx-ts#data-grid
```

```tsx
import { Spreadsheet } from '@ccomkhj/xlsx-ts';

export default function Page() {
  return (
    <main style={{ height: '100vh' }}>
      <Spreadsheet defaultValue={[
        ['Item', 'Cost'],
        ['Desk', 200],
        ['Chair', 90],
        ['Total', '=SUM(B2:B3)'],
      ]} />
    </main>
  );
}
```

That is a complete Next.js page. There is no stylesheet to import, no provider and no `dynamic(..., { ssr: false })`: the component marks itself as a client component, renders an empty frame on the server and fills it in the browser. Give it a parent with a height, or pass `height`.

React 18 or newer. One small dependency (`fflate`, for zip files).

## What you get

- **Excel's keyboard and mouse.** Copy, cut and paste with formulas adjusted, to and from Excel and Google Sheets; undo and redo; fill handle; point-and-click formula entry; F2, F4, Ctrl+arrows, Ctrl+D and [more than 70 shortcuts](docs/FEATURES.md#keyboard).
- **Over 500 functions**, including XLOOKUP, FILTER, LET, LAMBDA, dynamic arrays that spill, structured references and iterative calculation.
- **Formatting and analysis.** Number formats, conditional formatting, validation, tables, sort and filter, PivotTables, 28 chart types, sparklines, goal seek, comments, protection, print.
- **Design.** Thirteen themes, or one of your own; eight ways to decorate a block of cells in one click; a picture behind the cells.
- **Airtable's tables.** 30 field types, attachments, linked records with lookups and rollups, seven ways to view a table, an expanded record editor and comments on records.
- **Files.** Reads and writes `.xlsx` with styles, charts, tables, validation and conditional formats; CSV; a JSON snapshot for your database.
- **Your database.** Every cell can be a row in Postgres or SQLite that you query and change with SQL, or a line in a text file that Git can merge.
- **Collaboration.** Live editing with other people's selections and per-person undo, over any connection.
- **Size.** A million filled cells scroll at full frame rate. The headless engine runs in Node, route handlers and workers.

The [feature list](docs/FEATURES.md) goes through all of it and says what is missing or different from Excel.

## Put only the cells in your app

`chrome="cells"` leaves out everything that looks like a separate program. The cells take the font, text size, background and text colour from the element around them, dark mode included; they are as wide as their container and as high as their content.

![Line items inside a quoting app](docs/images/embedded.png)

```tsx
<section className="card">
  <h2>Items</h2>
  <Spreadsheet chrome="cells" accent="#1f6f5c" defaultValue={items} onChange={save} />
</section>
```

Everything Excel users do by habit still works: shortcuts, copy and paste, the fill handle, formulas typed or pointed at, undo, the right-click menu. Row numbers and column letters appear while the pointer or the keyboard is in the cells. A small bar at the selection has number formats, colours, sum and average. Enter below the last row starts a new one, Tab in the last column goes on to the next line, and the **+** buttons add a row or a column.

`maxHeight` makes long content scroll inside, `headings={false}` leaves the numbers and letters out, and `rows` with `columns` works in the same way. [examples/embedded](examples/embedded) is a small app with three such screens; run it with `npx vite --config examples/embedded/vite.config.ts`.

## Themes and decoration

![Six sheets in an app, each with its own theme](docs/images/themes.png)

```tsx
<Spreadsheet chrome="cells" theme="manuscript" defaultValue={wines} />
```

The themes are `slate`, `manuscript`, `ledger`, `mono`, `lagoon`, `lavender`, `blossom`, `citrus`, `midnight`, `graphite`, `blueprint`, `terminal` and `contrast`. A theme sets the paper, lines, headers, font, menus, charts and the colours offered for cells. Each light one has a dark version: with `chrome="cells"` it follows your page, otherwise set `mode` to `dark` or `auto`.

People choose a theme themselves on the **Design** tab, or with `chrome="cells"` from the right-click menu; resting the pointer on one shows it on the sheet. Their choice is part of the workbook, so it is saved, undone and shared like any other edit. `ref.current.exec('design')` opens the same panel from a button of yours.

Your own theme needs three colours. The rest follows from them, and can be set too:

```tsx
import { Spreadsheet, type SheetTheme } from '@ccomkhj/xlsx-ts';

const house: SheetTheme = {
  name: 'House', paper: '#fffdf8', ink: '#22201c', accent: '#8a3b12',
  font: 'Inter, sans-serif', lines: 'rows', radius: 12, header: { bg: '#f3e6d8' },
};

<Spreadsheet theme={house} themes={[house, 'mono', 'midnight']} />
```

`themes` is the list people choose from. With `themes={false}` there is none, and `theme` always applies. `onThemeChange` tells you what somebody chose, for example to store it beside your `rows`.

**Decorate** styles the block of cells around the cursor in one step: header, body and total row, which it finds by itself. The colours belong to the theme and change with it, and stripes stay even when rows are sorted or inserted. The same from code:

```ts
import { decorate, parseRange, setTheme } from '@ccomkhj/xlsx-ts/core';

setTheme(workbook, 'ledger');
decorate(workbook.sheets[0], parseRange('A1:D6')!, 'banner', { color: 2 });
```

The styles are `clean`, `banner`, `stripes`, `soft`, `boxed`, `tiles`, `report` and `headline`. In an Excel file, decoration and theme colours arrive as normal formats. Excel has no place for the paper, lines and font of a theme; they are kept in the file and return when it is opened here.

## Every cell in your database

Give the spreadsheet a `store`, and each cell is a row in your database. An edit saves only the cells it changed. What others change, in the sheet or with plain SQL, shows up a few seconds later and is merged with what you are typing. A route in Next.js, here with Postgres and [`pg`](https://www.npmjs.com/package/pg):

```ts
// app/api/sheets/[id]/route.ts
import { Pool } from 'pg';
import { postgresStore, storeHandler } from '@ccomkhj/xlsx-ts/core';

const pool = new Pool({ connectionString: process.env.DATABASE_URL });
type Context = { params: Promise<{ id: string }> };

export const { GET, POST } = storeHandler<Context>(async (req, { params }) => {
  const { id } = await params;
  return (await mayEdit(req, id)) ? postgresStore(pool, id) : null; // mayEdit is yours; null refuses
});
```

```tsx
'use client';
import { httpStore, Spreadsheet } from '@ccomkhj/xlsx-ts';

export const Budget = () => <Spreadsheet chrome="cells" store={httpStore('/api/sheets/budget')} defaultValue={[['Item', 'Cost']]} />;
```

The tables are made on first use, and `defaultValue` fills a new document. Then the cells are ordinary data:

```sql
select sheet, address, number from sheet_values where doc = 'budget' and number > 500;
update sheet_cells set value = '12' where doc = 'budget' and sheet_id = 1 and address = 'B3';
```

![Cells in an app and the same cells as database rows](docs/images/database.png)

- `sheet_cells` has `address`, `row_num`, `col_num`, `type`, `value`, `number`, `formula` and the format of each cell. A formula also has its last result in `value`; an open sheet brings the results up to date after a change with SQL. To replace a formula by a value, set `formula` to null as well.
- Dates are numbers of days, as in Excel. In Postgres: `date '1899-12-30' + number::int`.
- `sqliteStore(db, 'budget')` takes a database from `better-sqlite3` or `node:sqlite`. `sqlStore` takes any driver that can run statements in a transaction. `sqlSchema('postgres')` returns the tables for your own migrations. For another kind of database, write a `Store` with `load` and `save`.
- For someone who may only look, return `{ ...postgresStore(pool, id), save: undefined }`.
- On a server or in a job, `openStore(postgresStore(pool, 'budget'))` gives you the workbook; `await session.flush()` saves.
- Everyone's edits go through one revision number per document. That suits a team; for many people typing in the same sheet at once, use a [`CollabHost`](#work-together) and give its workbook a store on the server.

### In a Git repository

`toText(workbook)` writes a line per row, so a commit shows which rows changed and Git merges edits of different rows by itself. `fromText` reads it back, and `textStore` makes such a file a store.

```
{"sheet":1,"name":"Rota"}
["Day","Opens","Closes"]
["Monday","Ana","Jonas"]
```

`npm run database` in this repository starts a small app with both: the cells beside their rows in SQLite, and beside a text file with its `git diff`. It needs Node 22.5 or newer and nothing else.

## Show records, with React cells

`DataGrid` is a second component for the tables of an app: sorting, grouping, pivoting, totals, row selection, editing, copy and paste, Excel and CSV export. Its cells are your React components, and its options have the names AG Grid uses.

```tsx
import { DataGrid } from '@ccomkhj/xlsx-ts/grid';

<DataGrid rowData={lines} columnDefs={[{ field: 'product' }, { field: 'ordered', editable: true, aggFunc: 'sum' }]} getRowId={(p) => p.data.id} />
```

Coming from AG Grid, `npx xlsx-ts-from-ag-grid src/orders` changes the imports and themes for you. [The data grid](docs/DATAGRID.md) says what is the same, what is different and what is missing, with measurements.

## Edit records in a spreadsheet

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

![The Projects table as a kanban board](docs/images/board.png)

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

## On the server

`@ccomkhj/xlsx-ts/core` has no React and no DOM. Use it in server components, route handlers, jobs and tests. (The main entry is a client module, so import `Workbook` from `/core` in server code.)

```ts
import { readXlsx, sheetToCsv, Workbook, writeXlsx } from '@ccomkhj/xlsx-ts/core';

export async function POST(req: Request) {
  const wb = readXlsx(await req.arrayBuffer());
  const s = wb.sheets[0];
  wb.setRange(s, 0, 5, [['Total'], ['=SUM(B:B)']]);
  console.log(s.value(1, 5), sheetToCsv(s).length);
  return new Response(writeXlsx(wb) as BodyInit, {
    headers: { 'content-type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  });
}
```

Add your own functions once, before calculating, on every side that calculates:

```ts
import { defineFunction } from '@ccomkhj/xlsx-ts/core';

// 's' = plain value: errors pass through and arrays are handled for you
defineFunction('NETPRICE', 'Custom', 'gross, [rate]', 'Price without tax', 's', ([gross, rate]) => Number(gross) / (1 + Number(rate ?? 0.19)));
```

## Work together

One `CollabHost` per document orders the edits; each browser runs a `Collab`. Edits show immediately, merge by cell and by setting, follow rows and columns that others insert or delete, and undo takes back only your own changes. After a dropped connection the client resumes where it was.

```tsx
'use client';
import { useEffect, useState } from 'react';
import { connectCollab, Spreadsheet, Workbook } from '@ccomkhj/xlsx-ts';

export function Shared({ url, name }: { url: string; name: string }) {
  const [collab, setCollab] = useState<ReturnType<typeof connectCollab>>();
  useEffect(() => { const c = connectCollab(new Workbook(), url, { name }); setCollab(c); return () => c.disconnect(); }, [url, name]);
  return collab ? <Spreadsheet collab={collab} user={name} height="100vh" /> : null;
}
```

The server, here with [`ws`](https://www.npmjs.com/package/ws):

```js
import { WebSocketServer } from 'ws';
import { CollabHost, toJSON } from '@ccomkhj/xlsx-ts/core';

const host = new CollabHost(await loadSnapshot(), {
  onChange: (h) => saveSoon(toJSON(h.workbook)),
  allow: (user) => user.role !== 'viewer',
});
new WebSocketServer({ port: 4000 }).on('connection', async (ws, req) => {
  ws.pause();
  const user = await signedInUser(req); // e.g. { name: 'Sam', role: 'editor' }
  ws.resume();
  if (!user) return ws.close();
  const link = host.connect((m) => ws.send(m), user);
  ws.on('message', (m) => link.receive(String(m)));
  ws.on('close', link.close);
});
```

`loadSnapshot`, `saveSoon` and `signedInUser` are yours. What you pass to `connect` is what `allow` receives, and its `name` is the one other people see. Next.js route handlers don't hold WebSockets, so run the host as a small separate process.

## Props

| Prop | |
|---|---|
| `defaultValue`, `workbook` | Initial content, or a `Workbook` you own |
| `rows`, `columns`, `onRowsChange`, `getRowId` | Bind an array of records; return `false` from `onRowsChange` to refuse an edit. The function may be `async`, but only a `false` returned directly refuses |
| `store`, `onStoreStatus` | Cells in a database or a file, and whether everything is saved |
| `collab`, `cursors` | Live editing, or only other people's selections |
| `onChange`, `onSelectionChange`, `onSave`, `onOpen`, `onError`, `onButton`, `onReady` | Events |
| `uploadFile`, `maxFileSize` | Attachment storage |
| `cellImages` | Whether `IMAGE` formulas may load pictures from other sites; by default the user is asked per site |
| `readOnly`, `user`, `users` | Permissions and people |
| `extendLists` | Whether new entries under a list continue its format, formulas and total; on by default |
| `nonce` | For a Content Security Policy without `'unsafe-inline'` styles; a `<meta property="csp-nonce">` tag works too |
| `locale` | Number and date entry and display, such as `de-DE` or `pt-BR` |
| `theme`, `mode` (`light`, `dark`, `auto`), `accent` | A theme by name or of your own, its light or dark version, and the accent colour. `theme` also takes only `light`, `dark` or `auto` |
| `themes`, `onThemeChange` | Themes people can choose from, or `false`; and what they chose |
| `chrome` (`full`, `compact`, `minimal`, `cells`), `ribbon`, `formulaBar`, `sheetTabs`, `statusBar` | How much of the interface to show |
| `toolbarLeft`, `toolbarRight`, `menuItems` | Add your own controls and menu entries |
| `height`, `width`, `style`, `className`, `autoFocus`, `fileName`, `csv` | Placement and file options |

Every prop is documented in the type declarations.

## Develop

```bash
npm install
npm run dev        # playground at http://127.0.0.1:5199
npm run database   # cells in SQLite and in Git, at http://127.0.0.1:5197
npm test           # engine tests
npm run e2e        # browser tests
npm run build      # dist/
```

MIT licensed. Icons are from [Lucide](THIRD_PARTY_NOTICES.md).
