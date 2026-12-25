import type { ComponentType, CSSProperties, ReactNode } from 'react';

/** Ids of the two columns the grid makes itself. They are the ones saved column layouts of other grids already contain. */
export const SELECTION_COLUMN_ID = 'ag-Grid-SelectionColumn';
export const GROUP_COLUMN_ID = 'ag-Grid-AutoColumn';

type Fn<P, R> = (params: P) => R;
type OrFn<P, R> = R | Fn<P, R>;
export type SortDirection = 'asc' | 'desc' | null;
export type Pinned = 'left' | 'right' | null;
export type CellClass = string | string[] | undefined | null;
export type RowStyle = CSSProperties;

/** What every callback gets. `context` is the grid's `context` option. */
export interface GridCommon<Row = any, Context = any> { api: GridApi<Row>; context: Context }

export interface CellParams<Row = any, Value = any, Context = any> extends GridCommon<Row, Context> {
  value: Value;
  /** Missing on group rows and the grand total. */
  data: Row | undefined;
  node: IRowNode<Row>;
  column: Column<Row>;
  colDef: ColDef<Row>;
}
export interface ValueGetterParams<Row = any, Context = any> extends GridCommon<Row, Context> { data: Row | undefined; node: IRowNode<Row> | null; column: Column<Row>; colDef: ColDef<Row>; getValue: (colId: string) => any }
export interface ValueFormatterParams<Row = any, Value = any, Context = any> extends GridCommon<Row, Context> { value: Value | null | undefined; data: Row | undefined; node: IRowNode<Row> | null; column: Column<Row>; colDef: ColDef<Row> }
export interface ValueParserParams<Row = any, Value = any, Context = any> extends GridCommon<Row, Context> { newValue: any; oldValue: Value | null | undefined; data: Row; node: IRowNode<Row> | null; column: Column<Row>; colDef: ColDef<Row> }
export interface ValueSetterParams<Row = any, Value = any, Context = any> extends GridCommon<Row, Context> { newValue: any; oldValue: Value | null | undefined; /** A copy of the record: change it freely, your own object stays as it is. */ data: Row; node: IRowNode<Row> | null; column: Column<Row>; colDef: ColDef<Row> }
export interface CellClassParams<Row = any, Value = any, Context = any> extends GridCommon<Row, Context> { value: Value | null | undefined; data: Row | undefined; node: IRowNode<Row>; rowIndex: number; column: Column<Row>; colDef: ColDef<Row> }
export interface EditableCallbackParams<Row = any, Context = any> extends GridCommon<Row, Context> { data: Row | undefined; node: IRowNode<Row>; column: Column<Row>; colDef: ColDef<Row> }
export interface HeaderClassParams<Row = any, Context = any> extends GridCommon<Row, Context> { column?: Column<Row>; colDef?: ColDef<Row> | ColGroupDef<Row> }
export interface HeaderValueGetterParams<Row = any, Context = any> extends GridCommon<Row, Context> { column: Column<Row>; colDef: ColDef<Row>; /** Where the name is used: `csv` covers both CSV and Excel files. */ location: 'header' | 'csv' | 'toolPanel' | null }
export interface ITooltipParams<Row = any, Value = any, Context = any> extends GridCommon<Row, Context> { value?: Value | null; valueFormatted?: string | null; data?: Row; node?: IRowNode<Row>; column?: Column<Row>; colDef?: ColDef<Row>; location: 'cell' | 'header'; rowIndex?: number }
export interface ICellRendererParams<Row = any, Value = any, Context = any> extends GridCommon<Row, Context> {
  value: Value | null | undefined; valueFormatted: string | null | undefined; data: Row | undefined; node: IRowNode<Row>; column?: Column<Row>; colDef?: ColDef<Row>;
  /** Start editing this cell. */ setValue?: (value: Value | null | undefined) => void;
  refreshCell?: () => void;
}
export type CustomCellRendererProps<Row = any, Value = any, Context = any> = ICellRendererParams<Row, Value, Context>;
export interface ICellEditorParams<Row = any, Value = any, Context = any> extends GridCommon<Row, Context> {
  value: Value | null | undefined; data: Row; node: IRowNode<Row>; column: Column<Row>; colDef: ColDef<Row>; rowIndex: number;
  /** Key that started the edit, when it was typed over the cell. */ eventKey: string | null;
  /** End the edit; `true` drops what was typed. */ stopEditing: (cancel?: boolean) => void;
  formatValue: (value: any) => string; parseValue: (value: string) => any;
}
/** A React editor: call `onValueChange` with each new value. */
export type CustomCellEditorProps<Row = any, Value = any, Context = any> = ICellEditorParams<Row, Value, Context> & { initialValue: Value | null | undefined; onValueChange: (value: Value | null | undefined) => void };
export interface IAggFuncParams<Row = any, Value = any, Context = any> extends GridCommon<Row, Context> { /** Values of all records below the group. */ values: Value[]; column: Column<Row>; colDef: ColDef<Row>; rowNode: IRowNode<Row> }
export type AggFunc<Row = any, Value = any> = 'sum' | 'avg' | 'min' | 'max' | 'count' | 'first' | 'last' | Fn<IAggFuncParams<Row, Value>, any>;
export interface KeyCreatorParams<Row = any, Context = any> extends GridCommon<Row, Context> { value: any; data: Row | undefined; node: IRowNode<Row>; column: Column<Row>; colDef: ColDef<Row> }

export interface ColDef<Row = any, Value = any> {
  colId?: string;
  /** Property of the record; a path such as `supplier.name` works too. */ field?: string;
  headerName?: string; headerValueGetter?: OrFn<HeaderValueGetterParams<Row>, string>; headerTooltip?: string;
  headerClass?: CellClass | Fn<HeaderClassParams<Row>, CellClass>;
  /** Replaces the text of the header. */ headerComponent?: ComponentType<any>; headerComponentParams?: any;
  type?: string | string[];
  valueGetter?: Fn<ValueGetterParams<Row>, any>; valueFormatter?: Fn<ValueFormatterParams<Row, Value>, string>;
  valueParser?: Fn<ValueParserParams<Row, Value>, any>; /** Return whether the record changed. */ valueSetter?: Fn<ValueSetterParams<Row, Value>, boolean>;
  /** Set to false when pasted, filled and cleared values should not go through `valueParser`. */ useValueParserForImport?: boolean;
  /** Decides whether two values of a cell are the same. */ equals?: (a: Value | null | undefined, b: Value | null | undefined) => boolean;
  cellRenderer?: ComponentType<any> | ((params: any) => ReactNode); cellRendererParams?: OrFn<ICellRendererParams<Row, Value>, any>;
  cellClass?: CellClass | Fn<CellClassParams<Row, Value>, CellClass>; cellClassRules?: Record<string, Fn<CellClassParams<Row, Value>, boolean | null | undefined>>;
  cellStyle?: OrFn<CellClassParams<Row, Value>, CSSProperties | null | undefined>;
  tooltipField?: string; tooltipValueGetter?: Fn<ITooltipParams<Row, Value>, any>;
  editable?: OrFn<EditableCallbackParams<Row>, boolean>; singleClickEdit?: boolean;
  /** `text`, `number`, `select`, `date` or `largeText`, or a React component. The names of the AG Grid editors work too. */
  cellEditor?: string | ComponentType<any>; cellEditorParams?: OrFn<ICellEditorParams<Row, Value>, any>;
  suppressPaste?: boolean; suppressFillHandle?: boolean;
  enableCellChangeFlash?: boolean;
  width?: number; minWidth?: number; maxWidth?: number; flex?: number; resizable?: boolean; suppressSizeToFit?: boolean; suppressAutoSize?: boolean;
  hide?: boolean; lockVisible?: boolean; pinned?: Pinned | boolean; suppressMovable?: boolean; lockPosition?: boolean | 'left' | 'right';
  sortable?: boolean; sort?: SortDirection; sortIndex?: number | null; comparator?: (a: any, b: any, nodeA: IRowNode<Row>, nodeB: IRowNode<Row>, descending: boolean) => number;
  rowGroup?: boolean; rowGroupIndex?: number | null; enableRowGroup?: boolean; keyCreator?: Fn<KeyCreatorParams<Row>, string>;
  pivot?: boolean; pivotIndex?: number | null; enablePivot?: boolean; pivotComparator?: (a: string, b: string) => number;
  aggFunc?: AggFunc<Row> | null; enableValue?: boolean;
  getQuickFilterText?: Fn<GridCommon<Row> & { value: any; data: Row; node: IRowNode<Row>; column: Column<Row>; colDef: ColDef<Row> }, string>;
  suppressKeyboardEvent?: Fn<GridCommon<Row> & { event: KeyboardEvent; editing: boolean; node: IRowNode<Row>; data: Row | undefined; column: Column<Row>; colDef: ColDef<Row> }, boolean>;
  wrapText?: boolean;
  /** Accepted, without effect: this grid has no filter menu in the header. Filter `rowData`, or use `quickFilterText`. */
  filter?: any; filterParams?: any; suppressHeaderMenuButton?: boolean; suppressHeaderFilterButton?: boolean; suppressHeaderContextMenu?: boolean;
}
export interface ColGroupDef<Row = any> { groupId?: string; headerName?: string; children: (ColDef<Row> | ColGroupDef<Row>)[]; headerClass?: CellClass | Fn<HeaderClassParams<Row>, CellClass>; headerTooltip?: string; /** Accepted, without effect. */ marryChildren?: boolean; suppressStickyLabel?: boolean }

export interface ColumnState { colId: string; hide?: boolean | null; width?: number; flex?: number | null; pinned?: Pinned | boolean; sort?: SortDirection; sortIndex?: number | null; aggFunc?: AggFunc | null; rowGroup?: boolean | null; rowGroupIndex?: number | null; pivot?: boolean | null; pivotIndex?: number | null }
export interface ApplyColumnStateParams { state?: ColumnState[]; /** Also put the columns in the order of `state`. */ applyOrder?: boolean; /** For the columns that `state` leaves out. */ defaultState?: Omit<ColumnState, 'colId'> }

export interface Column<Row = any> {
  getColId(): string; getId(): string; getColDef(): ColDef<Row>; getActualWidth(): number; isVisible(): boolean; getPinned(): Pinned; isPinned(): boolean;
  getSort(): SortDirection; getSortIndex(): number | null; getAggFunc(): AggFunc | null | undefined; isRowGroupActive(): boolean; isPivotActive(): boolean;
  isCellEditable(node: IRowNode<Row>): boolean;
}
export interface IRowNode<Row = any> {
  id: string | undefined; data: Row | undefined;
  /** A row that stands for several records. */ group?: boolean; /** The grand total. */ footer?: boolean;
  /** Text and column of the group. */ key?: string | null; field?: string | null; rowGroupColumn?: Column<Row> | null; level: number; expanded?: boolean;
  parent: IRowNode<Row> | null; childrenAfterSort?: IRowNode<Row>[] | null; allLeafChildren?: IRowNode<Row>[] | null; allChildrenCount?: number | null;
  /** Results of the group's aggregations by column. */ aggData?: Record<string, any> | null;
  /** Position on screen, or null while the row is filtered out or inside a closed group. */ rowIndex: number | null; rowPinned?: 'bottom' | 'top' | null; selectable: boolean;
  isSelected(): boolean | undefined; setSelected(selected: boolean, clearOthers?: boolean, source?: SelectionEventSourceType): void; setExpanded(expanded: boolean): void; setDataValue(colId: string, value: any): boolean;
}

export type SelectionEventSourceType = 'api' | 'checkboxSelected' | 'rowClicked' | 'spaceKey' | 'uiSelectAll' | 'uiSelectAllFiltered' | 'uiSelectAllCurrentPage' | 'keyboardSelectAll' | 'rowDataChanged' | 'gridOptionsChanged' | 'selectableChanged' | 'apiSelectAll';
export type ColumnEventType = 'api' | 'uiColumnSorted' | 'uiColumnMoved' | 'uiColumnResized' | 'autosizeColumns' | 'gridOptionsChanged' | 'rowGroupChanged' | 'flex';
export interface GridEvent<Row = any, Context = any> extends GridCommon<Row, Context> { type: string }
export type GridReadyEvent<Row = any> = GridEvent<Row>; export type FirstDataRenderedEvent<Row = any> = GridEvent<Row>; export type RowDataUpdatedEvent<Row = any> = GridEvent<Row>; export type ModelUpdatedEvent<Row = any> = GridEvent<Row>;
export interface ColumnEvent<Row = any> extends GridEvent<Row> { source: ColumnEventType; column: Column<Row> | null; columns: Column<Row>[] | null }
export interface CellEvent<Row = any, Value = any> extends GridEvent<Row> { value: Value | null | undefined; data: Row | undefined; node: IRowNode<Row>; column: Column<Row>; colDef: ColDef<Row>; rowIndex: number | null; rowPinned?: 'bottom' | 'top' | null; event?: Event | null }
export type CellClickedEvent<Row = any> = CellEvent<Row>;
export type EditSource = 'edit' | 'paste' | 'rangeService' | 'api' | 'undo' | 'redo';
export interface CellValueChangedEvent<Row = any, Value = any> extends CellEvent<Row, Value> { data: Row; oldValue: Value | null | undefined; newValue: Value | null | undefined; /** `rangeService` is a fill or a cleared range. */ source: EditSource | undefined }
export interface RowEvent<Row = any> extends GridEvent<Row> { data: Row | undefined; node: IRowNode<Row>; rowIndex: number | null; event?: Event | null }
export type RowClickedEvent<Row = any> = RowEvent<Row>;
export interface SelectionChangedEvent<Row = any> extends GridEvent<Row> { source: SelectionEventSourceType }
export interface GetRowIdParams<Row = any, Context = any> extends GridCommon<Row, Context> { data: Row; level: number }
export interface RowClassParams<Row = any, Context = any> extends GridCommon<Row, Context> { data: Row | undefined; node: IRowNode<Row>; rowIndex: number }
export interface PostSortRowsParams<Row = any, Context = any> extends GridCommon<Row, Context> { /** Reorder in place. */ nodes: IRowNode<Row>[] }
export interface ProcessCellForExportParams<Row = any, Context = any> extends GridCommon<Row, Context> { value: any; node?: IRowNode<Row> | null; column: Column<Row>; type: 'csv' | 'excel' | 'clipboard' | 'dragCopy'; formatValue: (value: any) => string; parseValue: (value: string) => any }

export interface RowSelectionOptions<Row = any> {
  mode: 'singleRow' | 'multiRow'; /** Which rows a checkbox is shown on. */ checkboxes?: OrFn<CellClassParams<Row>, boolean>; headerCheckbox?: boolean; /** Rows the header checkbox takes. */ selectAll?: 'all' | 'filtered' | 'currentPage';
  /** Selecting a group selects its records. */ groupSelects?: 'self' | 'descendants' | 'filteredDescendants'; isRowSelectable?: (node: IRowNode<Row>) => boolean; enableClickSelection?: boolean; enableSelectionWithoutKeys?: boolean; hideDisabledCheckboxes?: boolean;
}
export interface CellSelectionOptions { handle?: { mode: 'fill' | 'range' } }
export interface ExcelStyle { id: string; numberFormat?: { format: string } }
export interface ExportParams<Row = any> { columnKeys?: (string | Column<Row>)[]; fileName?: string; /** Leave out groups' own rows. */ skipRowGroups?: boolean; skipColumnHeaders?: boolean; skipColumnGroupHeaders?: boolean; skipPinnedBottom?: boolean; onlySelected?: boolean; processCellCallback?: Fn<ProcessCellForExportParams<Row>, any> }
export interface ExcelExportParams<Row = any> extends ExportParams<Row> { sheetName?: string }
export interface CsvExportParams<Row = any> extends ExportParams<Row> { columnSeparator?: string; /** Prefix cells that a spreadsheet program would run as a formula. On by default. */ escapeFormulas?: boolean }
export interface CellRange<Row = any> { startRow: { rowIndex: number; rowPinned: null }; endRow: { rowIndex: number; rowPinned: null }; columns: Column<Row>[] }
export interface CellPosition<Row = any> { rowIndex: number; rowPinned: 'bottom' | 'top' | null; column: Column<Row> }

/** Colours and sizes. Every colour takes any CSS colour, also `var(--…)`. */
export interface GridTheme {
  accentColor?: string; backgroundColor?: string; foregroundColor?: string; borderColor?: string; fontFamily?: string; fontSize?: number | string;
  headerBackgroundColor?: string; headerTextColor?: string; headerFontSize?: number | string; headerFontWeight?: number | string; rowHoverColor?: string; selectedRowBackgroundColor?: string; oddRowBackgroundColor?: string;
  rangeSelectionBackgroundColor?: string; rangeSelectionBorderColor?: string; wrapperBorder?: boolean; wrapperBorderRadius?: number | string; columnBorder?: boolean; rowBorder?: boolean; headerRowBorder?: boolean; headerColumnBorder?: boolean; cellHorizontalPadding?: number;
}

export interface GridOptions<Row = any, Context = any> {
  rowData?: readonly Row[] | null; columnDefs?: (ColDef<Row> | ColGroupDef<Row>)[] | null; defaultColDef?: ColDef<Row>; context?: Context;
  /** Stable key of a record. Selection, open groups and focus stay with their record. */ getRowId?: Fn<GetRowIdParams<Row, Context>, string>;
  autoGroupColumnDef?: ColDef<Row>; groupDisplayType?: 'singleColumn' | 'multipleColumns'; /** Levels that start open; -1 opens all. A new value applies to groups already shown. */ groupDefaultExpanded?: number;
  pivotMode?: boolean; pivotRowTotals?: 'before' | 'after'; /** How many levels of pivot column groups start open; -1 for all. */ pivotDefaultExpanded?: number; removePivotHeaderRowWhenSingleValueColumn?: boolean; grandTotalRow?: 'top' | 'bottom' | 'pinnedBottom'; suppressAggFuncInHeader?: boolean;
  quickFilterText?: string; includeHiddenColumnsInQuickFilter?: boolean; isExternalFilterPresent?: () => boolean; doesExternalFilterPass?: (node: IRowNode<Row>) => boolean;
  postSortRows?: Fn<PostSortRowsParams<Row, Context>, void>; pinnedBottomRowData?: Row[] | null; pinnedTopRowData?: Row[] | null;
  rowSelection?: RowSelectionOptions<Row>; selectionColumnDef?: ColDef<Row>; cellSelection?: boolean | CellSelectionOptions; suppressCellFocus?: boolean; enableCellTextSelection?: boolean;
  singleClickEdit?: boolean; suppressClickEdit?: boolean; stopEditingWhenCellsLoseFocus?: boolean; /** Ctrl+Z and Ctrl+Y take back edits made in the grid. */ undoRedoCellEditing?: boolean; undoRedoCellEditingLimit?: number;
  processCellForClipboard?: Fn<ProcessCellForExportParams<Row, Context>, any>; processCellFromClipboard?: Fn<ProcessCellForExportParams<Row, Context>, any>; suppressCutToClipboard?: boolean; suppressClipboardPaste?: boolean; copyHeadersToClipboard?: boolean;
  getRowStyle?: Fn<RowClassParams<Row, Context>, RowStyle | undefined>; rowStyle?: RowStyle; getRowClass?: Fn<RowClassParams<Row, Context>, CellClass>; rowClass?: CellClass; rowClassRules?: Record<string, Fn<RowClassParams<Row, Context>, boolean | null | undefined>>;
  rowHeight?: number; headerHeight?: number; groupHeaderHeight?: number; domLayout?: 'normal' | 'autoHeight'; rowBuffer?: number; suppressColumnVirtualisation?: boolean; autoSizeStrategy?: { type: 'fitCellContents' | 'fitGridWidth' };
  tooltipShowDelay?: number; tooltipShowMode?: 'standard' | 'whenTruncated'; overlayNoRowsTemplate?: string; noRowsOverlayComponent?: ComponentType<any>; noRowsOverlayComponentParams?: any; suppressNoRowsOverlay?: boolean; loading?: boolean; loadingOverlayComponent?: ComponentType<any>;
  suppressContextMenu?: boolean; excelStyles?: ExcelStyle[]; defaultExcelExportParams?: ExcelExportParams<Row>; defaultCsvExportParams?: CsvExportParams<Row>; maintainColumnOrder?: boolean; suppressMovableColumns?: boolean;
  /** Locale of numbers in the built-in editors. The browser's own by default. */ locale?: string;
  /** Accepted, without effect: there is no panel to drag columns to, and moving columns is not animated. */ rowGroupPanelShow?: string; pivotPanelShow?: string; suppressColumnMoveAnimation?: boolean;

  onGridReady?: Fn<GridReadyEvent<Row>, void>; onFirstDataRendered?: Fn<FirstDataRenderedEvent<Row>, void>; onRowDataUpdated?: Fn<RowDataUpdatedEvent<Row>, void>; onModelUpdated?: Fn<ModelUpdatedEvent<Row>, void>;
  onSelectionChanged?: Fn<SelectionChangedEvent<Row>, void>; onCellValueChanged?: Fn<CellValueChangedEvent<Row>, void>;
  onCellClicked?: Fn<CellClickedEvent<Row>, void>; onCellDoubleClicked?: Fn<CellEvent<Row>, void>; onRowClicked?: Fn<RowClickedEvent<Row>, void>; onRowDoubleClicked?: Fn<RowEvent<Row>, void>; onCellFocused?: Fn<GridEvent<Row> & { rowIndex: number | null; column: Column<Row> | null }, void>;
  onCellEditingStarted?: Fn<CellEvent<Row>, void>; onCellEditingStopped?: Fn<CellEvent<Row> & { valueChanged: boolean; oldValue?: any; newValue?: any }, void>;
  onColumnMoved?: Fn<ColumnEvent<Row>, void>; onColumnVisible?: Fn<ColumnEvent<Row>, void>; onColumnPinned?: Fn<ColumnEvent<Row>, void>; onColumnResized?: Fn<ColumnEvent<Row> & { finished: boolean }, void>; onSortChanged?: Fn<ColumnEvent<Row>, void>;
  onColumnRowGroupChanged?: Fn<ColumnEvent<Row>, void>; onColumnPivotChanged?: Fn<ColumnEvent<Row>, void>; onColumnValueChanged?: Fn<ColumnEvent<Row>, void>; onColumnPivotModeChanged?: Fn<GridEvent<Row>, void>;
  onRowGroupOpened?: Fn<GridEvent<Row> & { node: IRowNode<Row>; expanded: boolean }, void>;
  onDragStarted?: Fn<GridEvent<Row>, void>; onDragStopped?: Fn<GridEvent<Row>, void>; onPasteStart?: Fn<GridEvent<Row> & { source: 'clipboard' }, void>; onPasteEnd?: Fn<GridEvent<Row> & { source: 'clipboard' }, void>; onCellSelectionChanged?: Fn<GridEvent<Row>, void>;
}

export interface RefreshCellsParams<Row = any> { rowNodes?: IRowNode<Row>[]; columns?: (string | Column<Row>)[]; force?: boolean; suppressFlash?: boolean }
type ColKey<Row> = string | Column<Row>;
/** Everything the grid can be asked from outside. */
export interface GridApi<Row = any> {
  getGridOption<K extends keyof GridOptions<Row>>(key: K): GridOptions<Row>[K]; setGridOption<K extends keyof GridOptions<Row>>(key: K, value: GridOptions<Row>[K]): void; updateGridOptions(options: GridOptions<Row>): void;
  isDestroyed(): boolean; destroy(): void;
  getColumn(key: ColKey<Row>): Column<Row> | null; getColumns(): Column<Row>[] | null; getAllDisplayedColumns(): Column<Row>[]; getDisplayedCenterColumns(): Column<Row>[]; getDisplayNameForColumn(column: Column<Row>, location: 'header' | 'csv' | 'toolPanel' | null): string;
  getColumnState(): ColumnState[]; applyColumnState(params: ApplyColumnStateParams): boolean; resetColumnState(): void; setColumnsVisible(keys: ColKey<Row>[], visible: boolean): void; setColumnsPinned(keys: ColKey<Row>[], pinned: Pinned): void; setColumnWidths(widths: { key: ColKey<Row>; newWidth: number }[]): void; moveColumns(keys: ColKey<Row>[], toIndex: number): void;
  autoSizeColumns(keys: ColKey<Row>[]): void; autoSizeAllColumns(): void; sizeColumnsToFit(): void; isPivotMode(): boolean;
  getRowNode(id: string): IRowNode<Row> | undefined; getDisplayedRowAtIndex(index: number): IRowNode<Row> | undefined; getDisplayedRowCount(): number; getPinnedBottomRow(index: number): IRowNode<Row> | undefined;
  forEachNode(callback: (node: IRowNode<Row>, index: number) => void): void; forEachLeafNode(callback: (node: IRowNode<Row>) => void): void; forEachNodeAfterFilter(callback: (node: IRowNode<Row>, index: number) => void): void; forEachNodeAfterFilterAndSort(callback: (node: IRowNode<Row>, index: number) => void): void;
  getCellValue<V = any>(params: { rowNode: IRowNode<Row>; colKey: ColKey<Row>; useFormatter?: boolean }): V | null | undefined;
  getSelectedRows(): Row[]; getSelectedNodes(): IRowNode<Row>[]; setNodesSelected(params: { nodes: IRowNode<Row>[]; newValue: boolean; source?: SelectionEventSourceType }): void; selectAll(mode?: 'all' | 'filtered' | 'currentPage', source?: SelectionEventSourceType): void; deselectAll(mode?: 'all' | 'filtered' | 'currentPage', source?: SelectionEventSourceType): void;
  expandAll(): void; collapseAll(): void; refreshCells(params?: RefreshCellsParams<Row>): void; redrawRows(params?: { rowNodes?: IRowNode<Row>[] }): void; refreshHeader(): void; onFilterChanged(): void; refreshClientSideRowModel(): void;
  ensureIndexVisible(index: number, position?: 'top' | 'bottom' | 'middle' | null): void; ensureNodeVisible(node: IRowNode<Row>, position?: 'top' | 'bottom' | 'middle' | null): void; ensureColumnVisible(key: ColKey<Row>, position?: 'auto' | 'start' | 'middle' | 'end'): void;
  startEditingCell(params: { rowIndex: number; colKey: ColKey<Row>; key?: string }): void; stopEditing(cancel?: boolean): void; getEditingCells(): CellPosition<Row>[]; getCellEditorInstances(): unknown[]; undoCellEditing(): void; redoCellEditing(): void;
  setFocusedCell(rowIndex: number, colKey: ColKey<Row>, rowPinned?: 'bottom' | 'top' | null): void; getFocusedCell(): CellPosition<Row> | null; clearFocusedCell(): void; getCellRanges(): CellRange<Row>[] | null; clearCellSelection(): void; copySelectedRangeToClipboard(params?: { includeHeaders?: boolean }): void;
  /** The Excel writer is loaded on first use, so both answer with a promise. */ getDataAsExcel(params?: ExcelExportParams<Row>): Promise<Blob>; exportDataAsExcel(params?: ExcelExportParams<Row>): Promise<void>; getDataAsCsv(params?: CsvExportParams<Row>): string | undefined; exportDataAsCsv(params?: CsvExportParams<Row>): void;
}
