# Look and feel

## Put only the cells in your app

`chrome="cells"` leaves out everything that looks like a separate program. The cells take the font, text size, background and text colour from the element around them, dark mode included; they are as wide as their container and as high as their content.

![Line items inside a quoting app](images/embedded.png)

```tsx
<section className="card">
  <h2>Items</h2>
  <Spreadsheet chrome="cells" accent="#1f6f5c" defaultValue={items} onChange={save} />
</section>
```

Everything Excel users do by habit still works: shortcuts, copy and paste, the fill handle, formulas typed or pointed at, undo, the right-click menu. Row numbers and column letters appear while the pointer or the keyboard is in the cells. A small bar at the selection has number formats, colours, sum and average. Enter below the last row starts a new one, Tab in the last column goes on to the next line, and the **+** buttons add a row or a column.

`maxHeight` makes long content scroll inside, `headings={false}` leaves the numbers and letters out, and `rows` with `columns` works in the same way. [examples/embedded](../examples/embedded) is a small app with three such screens; run it with `npx vite --config examples/embedded/vite.config.ts`.

## Themes and decoration

![Six sheets in an app, each with its own theme](images/themes.png)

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
