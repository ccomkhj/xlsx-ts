# AG Grid replaced in a real app

[sd-parseq](https://github.com/rewbs/sd-parseq) by Robin Fernandes is an open-source keyframe editor for AI animation. Its central grid is AG Grid. [xlsx-ts.patch](xlsx-ts.patch) puts xlsx-ts in its place; the graph, dialogs, undo and saving of the app stay as they are.

![The keyframe grid with AG Grid and with xlsx-ts](../../docs/images/sd-parseq.png)

## What changed

- `ParseqGrid.tsx` is written anew: 173 lines instead of 378. Selecting a range and deleting it was code of the app; now it comes with the grid.
- New for people using it: formulas in a cell, copy and paste of ranges, the fill handle, and undo inside the grid.
- The app calls AG Grid's `api` in many places. The component answers the same calls, so those places didn't change.
- `package.json` loses `ag-grid-community` and `ag-grid-react`.

## What is different or missing

- The tooltip with a keyframe's time in seconds and beats, and the popup with its whole prompt, are gone.
- With positions in seconds or beats, the first column no longer shows the frame number as well.
- Interpolated values are rounded to four decimals.
- A calculation needs an equals sign: `=1/3`. Without it, `1/3` is read as a date, as in Excel, and ends up as a large number.
- The app's script grows by about 300 kB with gzip, as xlsx-ts brings formulas, charts and `.xlsx` files that this app doesn't use.

## Try it

```bash
git clone https://github.com/rewbs/sd-parseq && cd sd-parseq
git checkout 12e91260ea2c6cb853d974ca3b6e9aef87511207
git apply path/to/xlsx-ts/examples/sd-parseq/xlsx-ts.patch
npm install --legacy-peer-deps
npm start
```

sd-parseq is under the [MIT license](LICENSE), copyright 2022 Robin Fernandes. It is not connected with this project.
