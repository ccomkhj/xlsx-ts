# xlsx-ts

A spreadsheet for React and Next.js that works the way Excel does, with Airtable's typed fields, attachments, linked records and views on the same data.

## In a real app

[sd-parseq](https://github.com/rewbs/sd-parseq), an open-source animation editor, uses AG Grid for its keyframes. Here xlsx-ts takes its place, and the rest of the app carries on as before:

![The keyframe grid of sd-parseq, first with AG Grid, then with xlsx-ts and the graph that follows it](docs/images/sd-parseq.png)

The grid component went from 378 lines to 173, and gained formulas, the fill handle, and copy and paste of ranges. See [the patch, and what is different](examples/sd-parseq).

## Quick start

```bash
npm install github:ccomkhj/xlsx-ts
```

```tsx
import { Spreadsheet } from '@ccomkhj/xlsx-ts';

export default function Page() {
  return (
    <Spreadsheet
      height="100vh"
      defaultValue={[
        ['Item', 'Cost'],
        ['Desk', 200],
        ['Chair', 90],
        ['Total', '=SUM(B2:B3)'],
      ]}
    />
  );
}
```

That is a complete Next.js page: no stylesheet, provider or `dynamic` import needed. Requires React 18 or newer.

## What you get

- **Excel habits work.** Shortcuts, fill handle, undo, and copy and paste to and from Excel and Google Sheets.
- **Over 500 functions**, including XLOOKUP, FILTER, LAMBDA and arrays that spill.
- **Analysis.** PivotTables, 28 chart types, conditional formatting, validation, sort and filter.
- **Airtable-style tables.** 30 field types, with kanban, gallery, calendar, timeline and form views.
- **Real files.** Reads and writes `.xlsx` and CSV, plus JSON snapshots.
- **Fast.** A million filled cells scroll smoothly, and the engine also runs without a browser.

See [all features, shortcuts and differences from Excel](docs/FEATURES.md).

## Fits into your app

`chrome="cells"` shows only the cells, in your page's own font and colours:

```tsx
<Spreadsheet chrome="cells" defaultValue={items} onChange={save} />
```

![Line items inside a quoting app](docs/images/embedded.png)

## Guides

| I want to | Read |
|---|---|
| Embed only the cells, or change the theme | [Look and feel](docs/appearance.md) |
| Edit an array of records | [Data grid](docs/data.md#use-it-as-a-data-grid) |
| Open and save `.xlsx` files | [Files](docs/data.md#open-and-save-files) |
| Store uploaded files | [Attachments](docs/data.md#attachments) |
| Add typed fields and kanban views | [Tables](docs/data.md#tables-with-fields-and-views) |
| Keep cells in Postgres, SQLite or Git | [Storage](docs/storage.md) |
| Use it in Node, or add my own functions | [Server](docs/server.md) |
| Let people edit together live | [Collaboration](docs/collaboration.md) |
| Look up a prop | [Props](docs/props.md) |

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
