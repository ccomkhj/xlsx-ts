# Features

What the component does, compared with Excel and Airtable, and where it falls short of them. "Tested" claims below come from this repository's unit and browser tests and from comparing results with LibreOffice; nothing here has been checked in a running copy of Microsoft Excel yet.

## Spreadsheet

| Area | Included |
|---|---|
| Lists | A new entry under a list takes over its format, the formulas its rows share, and a place in the total below it; `extendLists={false}` turns this off |
| Editing | Enter and edit modes, in-cell and formula-bar editing, point mode across sheets, function autocomplete with argument hints, matching-bracket and reference colours, autocomplete from the column, line breaks, IME input |
| Clipboard | Copy and cut with adjusted references, multiple ranges, paste special (values, formulas, formats, widths, transpose, skip blanks, arithmetic, link), HTML and text to and from other programs, format painter, pictures |
| Quick Analysis | Conditional formats, recommended charts, totals, running totals, tables and sparklines for the selection |
| Fill | Numbers, dates, times, weekdays, months, text with numbers, custom lists, growth and linear series, right-drag options, double-click to fill down, flash fill. Dropdowns and conditional formats are filled along |
| Rows and columns | Insert, delete, hide, group, auto-fit, freeze, 1,048,576 rows by 16,384 columns |
| Formatting | Fonts, fills, borders including diagonal, alignment, wrap, rotation, merge, cell styles, all number format codes including sections, conditions, fractions and elapsed time |
| Conditional formatting | Cell rules, top and bottom, average, duplicates, dates, formula, colour scales, data bars, icon sets |
| Validation | Lists, numbers, dates, text length, formula, input and error messages |
| Data | Sort by value, colour or custom list on several levels; filters with conditions, colours, top N and search; remove duplicates; text to columns with a destination; subtotals that are replaced when run again and can be removed; goal seek |
| Tables | Banded styles, calculated columns, totals row, structured references, automatic growth. Formulas, charts, names and rules that cover a whole column grow with it |
| PivotTables | Rows, columns, values, filters, calculated fields, date and number grouping, show values as (running totals, ranks and differences along the field you choose), collapsing groups, drill-down. The field list opens beside the selected PivotTable. Renaming a column of the source table keeps the PivotTable working. Formatting stays with its items after a refresh. Their cells can only be changed through their fields or source |
| Slicers | Filter tables, or one or more PivotTables, with buttons on the sheet |
| Charts | Column, bar, line and area (plain, stacked, 100%), pie, doughnut, scatter, bubble, radar, combo, waterfall, funnel, treemap, histogram, box plot, candlestick, heatmap, gauge; combo charts with stacked columns; trend lines with order or period, secondary axis, data labels, PNG and SVG export |
| Review | Threaded comments, notes, sheet and workbook protection, change history |
| Printing | Page setup with orientation, paper, margins, scaling, one or more print areas, repeated rows and columns, row and column breaks, centring, page order, first page number, black and white, headers and footers with their own first and even pages; wide sheets on further pages when a percentage is set; prints chips, stars, thumbnails, charts and sparklines as shown |
| Other | Sheets selected together and edited together, sparklines, pictures and shapes (links, rotation, cropping kept from files), links, named ranges, trace precedents and dependents, find and replace with wildcards, dark mode, touch |

Where it deliberately differs from Excel:

- Pasting, filling, formatting, clearing and deleting in a filtered list never touch the rows the filter hides. Excel overwrites hidden rows when you paste several rows.
- Panes are not frozen when the frozen part would fill the window. Excel freezes it anyway and the rest cannot be scrolled.
- A file whose panes were frozen while scrolled down opens with the rows above them frozen too. Excel keeps those rows out of reach.
- Text that only looks like a formula, such as `- call back` or `+1-800-555-0100`, stays text.
- Printing shrinks wide sheets to the width of the page unless you set a percentage. Excel prints the extra columns on further pages.
- With several sheets selected, typing, pasting, filling, formatting, inserting, deleting and page setup change all of them, or none when one refuses. Printing prints all of them, and Replace all searches all of them. Sorting, filters, tables, charts, PivotTables, moving cells and other single-sheet commands ask you to ungroup first. Going to a sheet outside the group ends it.
- At most 50,000 rows are printed at once; a print area picks others.
- Moving the last cells of a range further away makes the range longer, so a total keeps them. This happens only when the cells in between are empty; otherwise, and when they move closer, the range stays as it was.
- When two array results want the same cells, one of them shows `#SPILL!`. An array entered with Ctrl+Shift+Enter always keeps its place.
- Protecting or unprotecting a sheet or the workbook clears the undo history, so Undo cannot lift a protection.
- On a protected sheet the "Edit objects", "Use PivotTables", "Sort" and "Use filters" permissions also cover slicers, charts, record views and the field list. Code that uses the workbook directly is not restricted.
- A record added to a filtered view stays visible until you select another one.
- Find looks at both what a cell shows and what was typed.
- Cutting cells in one spreadsheet and pasting them into another one on the same page copies them.

### Only the cells, inside your app

`chrome="cells"` shows no ribbon, formula bar, tabs or status bar. Font, text size and colours come from the element around the component and follow it when the page changes to dark mode. The grid ends where the content ends, fills the width, and grows as rows and columns are added. Row numbers and column letters appear while the cells are in use. A bar at the selection has formats, colours, alignment, sum and average; a formula shows at its cell and opens for editing when clicked. The page keeps scrolling when the pointer is over the cells. Commands without a button are in the right-click menu and on their usual shortcuts. Sheet tabs are hidden; pass `sheetTabs` to show them.

### Records with React cells

`DataGrid` from `@ccomkhj/xlsx-ts/grid` is a separate component for the tables of an app. It has [a page of its own](DATAGRID.md).

### Design

- Thirteen themes for the whole spreadsheet, with a dark version of each light one. A theme covers paper, lines, headers, font, menus, charts, table styles and the colours offered for cells. Pointing at one previews it.
- A theme of one's own from the paper, text and accent colour, a font, lines and shading of every other row; or from code with `theme` and `themes`.
- Eight decorations for a block of cells, in the six colours of the theme: Clean, Banner, Stripes, Soft, Boxed, Tiles, Report and Headline. Header and total row are found by themselves and can be set by hand. Inside a table, the matching table style is applied.
- Fill, font and border colours picked from the theme change with it; standard and custom colours stay.
- A picture behind the cells of a sheet, with adjustable strength. One from another site loads only after the user allows it, as with `IMAGE`.
- Prints are on white paper, with the colours and font of the theme.

## Formulas

Over 500 functions: math, statistics, text, dates, lookup, logic, finance, engineering, database and array functions, including `LET`, `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `FILTER`, `SORTBY`, `UNIQUE`, `XLOOKUP`, `TEXTSPLIT`, `GROUPBY` and `PIVOTBY`. Results spill, `#` and `@` work, and iterative calculation can be switched on for circular references.

Differences from Excel:

- `CUBE*`, `WEBSERVICE`, `RTD` and other functions that need Excel's servers or add-ins return an error. A file that uses them keeps the last calculated value.
- `FORECAST.ETS` uses the same method, but its fitted parameters, and so the last digits, can differ.
- Arrays of references are not supported, e.g. `SUBTOTAL(3, OFFSET(A1, ROW(1:9), 0))`.
- `IMAGE` asks before it loads a picture from another site, because its address can contain cell values. The `cellImages` prop allows or blocks this without asking. The picture is drawn only in the cell whose own formula calls `IMAGE`.
- VBA macros and Office Scripts do not run.
- Work is limited so that one formula cannot freeze the page: an array holds up to 5 million cells, and a formula that calls a `LAMBDA` more than 10 million times returns `#NUM!`.
- `REGEXTEST`, `REGEXEXTRACT` and `REGEXREPLACE` use JavaScript syntax. Patterns that could take exponential time run on a slower matcher whose time stays in proportion to the text.

## Fields and views

| Area | Included |
|---|---|
| Text and numbers | Single line, long text, number, currency, percent, progress, rating, duration, barcode, URL, email, phone |
| Choices | Single select, multiple select, checkbox, user |
| Dates | Date, date and time |
| Files | Attachments with thumbnails, full-window preview, drag and drop, paste, your own upload function |
| Relations | Linked records, lookup, rollup, count. A link belongs to its record, so renaming a record or having two with the same name does not break it |
| Computed | Formula, autonumber, created and modified time, created and modified by, button |
| Views | Sheet, grouped grid, kanban, gallery, calendar, timeline, form |
| View settings | Filters with and/or, sorts, groups up to several levels, hidden and reordered fields, colours, row height, summaries, search; saved with the workbook |
| Protection | Autonumber, created, modified, lookup, rollup and count columns cannot be overwritten by typing, pasting, filling or clearing |
| Records | Expanded editor, comments, duplicate, previous and next |

All of this is the same data as the sheet: a formula can sum a kanban column, and a pasted range fills typed fields.

Not included: automations, interface designer, record-level permissions, synced tables, and Airtable's scripting and extension marketplace. `onChange`, `onButton` and the headless engine are the hooks for building those in your app.

## Files

`.xlsx` files are read and written with values, formulas, styles, merges, sizes, frozen panes, tables, filters, conditional formats, validation, names, comments, pictures, charts, sparklines, protection and page setup. These do not survive a trip through `.xlsx` unchanged:

- PivotTables from Excel and LibreOffice open live when their source is in the same file. Those that use label or value filters, items grouped by hand, calculated items or an external source stay plain cells. PivotTables are written as cells plus a private part that this package reads back, so in Excel they are plain cells.
- Attachments, field types and views are stored in that private part. Excel keeps the cell text and ignores the rest, and drops it when it saves the file.
- Slicers are written as a box that lists what they let through. The filter itself is written.
- Waterfall, funnel, treemap, histogram, box plot, heatmap and gauge charts are written as the nearest classic chart.
- Theme colours of cells stay theme colours; those of charts, shapes and tabs become plain colours. The paper, lines and font of a theme and a pale background picture are kept in the file but not shown by Excel. Gradient fills become solid, and grouped shapes are separated.
- What-If data tables (`{=TABLE(…)}`) become their last values.
- Authors of old-style notes, the names of cell styles and ranges that some users may edit on a protected sheet are not kept.
- Macros and form controls are not kept.

Use `toJSON` for your own storage. It keeps everything.

## Collaboration

Edits are ordered by one host per document, and every copy ends up the same; a test makes random conflicting edits from three people and compares the results. When two people change the same cell or the same setting at once, the edit that reaches the host last wins. Values, formats and comments of one cell count separately. An edit made while someone else sorts, inserts or deletes stays with its record. PivotTables and filters that two people changed at once are worked out again from the merged settings, and formulas follow a name, table or column that was renamed at the same moment. If the host starts anew from a saved document, edits made offline find their rows by content. If a table has other content beside it, two people who add a row at the same moment write into the same row; give shared tables their own sheet.

### Cells in a database

With `store`, every cell is a row of its own in Postgres, SQLite or a store you write. Saves happen about 0.3 seconds after an edit and hold only what changed; 100,000 cells take under 2 seconds to save the first time in Postgres and half a second to open. Two people's edits are merged by the same rules as above, and a test makes random simultaneous edits, with lost answers in between, and compares the results. Inserting or deleting rows near the top of a large sheet rewrites the rows below. When the server can't be reached, editing goes on and is saved later; edits are lost if the page is closed before that, and the browser asks first. Other people's selections are only shown with `collab`.

The text for Git leaves out results of formulas, which are calculated on opening. Two branches that both insert rows in the same place give an ordinary Git conflict; `fromText` names the line. References in formulas don't follow rows that the other branch inserted.

## Performance

Measured in this repository on a cloud container, so treat them as rough:

| | |
|---|---|
| Draw a frame while scrolling 1.2 million filled cells | 2 ms typical |
| Recalculate 100,000 formulas after one edit | 0.1 s |
| Load and calculate 100,000 formulas | 1.5 s |
| Calculate 100,000 running totals (`SUM(A$1:A1)` filled down) | 0.5 s |
| Insert a row above 100,000 formulas | 0.3 s |
| Read or write an `.xlsx` with 1,000,000 cells | 1 to 2 s each |
| Added to a Next.js page | about 400 kB with gzip, 330 kB with Brotli |

## Keyboard

On a Mac, Cmd works in place of Ctrl. Press the shortcut list button in the File menu to search these.

| Edit | |
|---|---|
| Ctrl+Z, Ctrl+Y | Undo, redo |
| Ctrl+C, Ctrl+X, Ctrl+V | Copy, cut, paste |
| Ctrl+Shift+V, Ctrl+Alt+V | Paste values, paste special |
| F2, Alt+Enter, Ctrl+Enter | Edit, line break, fill the selection |
| Enter after copying | Paste and end copy mode |
| Ctrl+D, Ctrl+R, Ctrl+E | Fill down, fill right, flash fill |
| Ctrl+;, Ctrl+Shift+:, Ctrl+' | Date, time, formula from above |
| F4 | Repeat; while editing, cycle `$` |

| Move and select | |
|---|---|
| Ctrl+Arrow, Shift+Arrow | Edge of the data, extend |
| Ctrl+Home, Ctrl+End | First cell, last used cell |
| Ctrl+A, Ctrl+Space, Shift+Space | Region then all, column, row; in a table, its own column or row first |
| Shift+Backspace, Ctrl+. | Only the active cell, next corner of the selection |
| F6, Shift+F6 | Leave the grid forwards, backwards |
| Ctrl+G, Ctrl+F, Ctrl+H | Go to, find, replace |
| Ctrl+PageUp, Ctrl+PageDown | Previous, next sheet |
| Ctrl+click, Shift+click on tabs | Select several sheets |
| F8, Alt+; | Extend mode, visible cells |

| Formulas and data | |
|---|---|
| Alt+=, Shift+F3, Ctrl+F3 | AutoSum, insert function, names |
| Ctrl+Shift+Enter, F9 | Array formula, calculate |
| Ctrl+[, Ctrl+], Ctrl+` | Precedents, dependents, show formulas |
| Ctrl+L, Ctrl+Shift+L, Alt+Down | Table, filter, open the list |
| Ctrl+Shift+Plus, Ctrl+- | Insert, delete |
| Ctrl+9, Ctrl+0 | Hide rows, hide columns |
| F11, Shift+F11, Ctrl+Q | Chart, new sheet, quick analysis |

| Format and records | |
|---|---|
| Ctrl+B, Ctrl+I, Ctrl+U, Ctrl+5 | Bold, italic, underline, strikethrough |
| Ctrl+1 | Format cells |
| Ctrl+Shift+~ ! $ % # | General, number, currency, percent, date |
| Ctrl+K, Shift+F2, Ctrl+Alt+M | Link, note, comment |
| Ctrl+Shift+K, Space | Expand record, toggle or preview |
| Ctrl+S, Ctrl+P | Save, print |
