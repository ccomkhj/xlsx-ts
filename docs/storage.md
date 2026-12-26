# Storage: a database or Git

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

![Cells in an app and the same cells as database rows](images/database.png)

- `sheet_cells` has `address`, `row_num`, `col_num`, `type`, `value`, `number`, `formula` and the format of each cell. A formula also has its last result in `value`; an open sheet brings the results up to date after a change with SQL. To replace a formula by a value, set `formula` to null as well.
- Dates are numbers of days, as in Excel. In Postgres: `date '1899-12-30' + number::int`.
- `sqliteStore(db, 'budget')` takes a database from `better-sqlite3` or `node:sqlite`. `sqlStore` takes any driver that can run statements in a transaction. `sqlSchema('postgres')` returns the tables for your own migrations. For another kind of database, write a `Store` with `load` and `save`.
- For someone who may only look, return `{ ...postgresStore(pool, id), save: undefined }`.
- On a server or in a job, `openStore(postgresStore(pool, 'budget'))` gives you the workbook; `await session.flush()` saves.
- Everyone's edits go through one revision number per document. That suits a team; for many people typing in the same sheet at once, use a [`CollabHost`](collaboration.md) and give its workbook a store on the server.

### In a Git repository

`toText(workbook)` writes a line per row, so a commit shows which rows changed and Git merges edits of different rows by itself. `fromText` reads it back, and `textStore` makes such a file a store.

```
{"sheet":1,"name":"Rota"}
["Day","Opens","Closes"]
["Monday","Ana","Jonas"]
```

`npm run database` in this repository starts a small app with both: the cells beside their rows in SQLite, and beside a text file with its `git diff`. It needs Node 22.5 or newer and nothing else.
