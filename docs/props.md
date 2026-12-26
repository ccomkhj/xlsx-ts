# Props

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

Methods on the ref are listed under [Open and save files](data.md#open-and-save-files).
