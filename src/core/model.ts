import type { ThemeChoice } from './themes.js';
import type { Range } from './address.js';
import type { Formula } from './formula/formula.js';
import type { Scalar } from './formula/values.js';
import type { CalcNode } from './graph.js';
import type { Style, StylePatch } from './style.js';

export interface Attachment {
  id: string; name: string; /** MIME type */ type: string; size: number;
  /** Where the file can be fetched: https, blob: or data: URL. */
  url: string; thumbnail?: string; width?: number; height?: number;
}
export interface CommentEntry { id: string; author: string; text: string; /** ISO timestamp */ at: string }
export interface CommentThread { entries: CommentEntry[]; resolved?: boolean }
export interface RichRun { text: string; style?: Pick<Style, 'font' | 'size' | 'bold' | 'italic' | 'underline' | 'strike' | 'color' | 'vertAlign'> }
export interface CellExtra {
  link?: { url: string; tip?: string };
  note?: string;
  thread?: CommentThread;
  files?: Attachment[];
  rich?: RichRun[];
  /** Identity of a record that others link to, kept in its first cell. */ rid?: string;
  /** Records behind the names in a link field, in their order; null where only the name is known. */ links?: (string | null)[];
  /** Marks the cell to render as a checkbox control. */
  checkbox?: boolean;
}
/** Treat as immutable except for `v` of formula/spilled cells, which the calculator writes in place. */
export interface Cell {
  v: Scalar;
  f?: Formula;
  /** Style table index. */
  s: number;
  x?: CellExtra;
  node?: CalcNode;
  /** Set when the value was spilled here by another cell's array formula. */
  p?: CalcNode;
  /** Set when the cell only exists because something spilled here: the style it took from its row or column. */
  made?: number;
}
export interface DimInfo {
  /** Pixels at 100% zoom. */
  size?: number; hidden?: boolean; /** Hidden by a filter. */ filtered?: boolean;
  /** Default style for cells in this row/column. */
  s?: number; /** Outline depth 0-7. */ level?: number; collapsed?: boolean;
  /** Row height was set by hand and must not auto-fit. */ fixed?: boolean;
  /** Column width that came from its content and may still grow with it. */ fit?: boolean;
}

export type FieldType = 'text' | 'longText' | 'number' | 'currency' | 'percent' | 'date' | 'datetime' | 'duration' | 'checkbox' | 'singleSelect' | 'multiSelect'
  | 'user' | 'attachment' | 'url' | 'email' | 'phone' | 'rating' | 'progress' | 'formula' | 'link' | 'lookup' | 'rollup' | 'count' | 'autoNumber' | 'createdTime' | 'modifiedTime' | 'createdBy' | 'modifiedBy' | 'button' | 'barcode';
export interface SelectOption { id: string; name: string; color?: string }
export interface UserInfo { id: string; name: string; email?: string; avatar?: string; color?: string }
export interface FieldOptions {
  options?: SelectOption[]; precision?: number; symbol?: string; max?: number;
  ratingIcon?: 'star' | 'heart' | 'flag' | 'thumb'; color?: string; multiple?: boolean;
  dateFormat?: string; includeTime?: boolean; durationFormat?: string;
  /** link: target table name. lookup/rollup/count: name of the link column in this table. */
  table?: string; linkColumn?: string; targetColumn?: string; rollup?: 'SUM' | 'AVERAGE' | 'MIN' | 'MAX' | 'COUNT' | 'COUNTA' | 'JOIN' | 'UNIQUE' | 'AND' | 'OR';
  accept?: string; buttonLabel?: string; buttonUrl?: string; defaultValue?: string; required?: boolean;
}
export interface TableColumn {
  id: string; name: string; type?: FieldType; options?: FieldOptions; description?: string;
  /** Calculated column formula, without `=`, relative to the first data row. */
  formula?: string;
  /** Totals row: SUBTOTAL function name, `custom`, or a label. */
  total?: 'none' | 'average' | 'count' | 'countNums' | 'max' | 'min' | 'sum' | 'stdDev' | 'var' | 'custom'; totalLabel?: string;
}
export type FilterOp = 'eq' | 'ne' | 'gt' | 'gte' | 'lt' | 'lte' | 'contains' | 'notContains' | 'begins' | 'ends' | 'empty' | 'notEmpty' | 'between' | 'isAnyOf' | 'isNoneOf' | 'hasAllOf' | 'before' | 'after' | 'on' | 'withinLast' | 'withinNext' | 'today' | 'thisWeek' | 'thisMonth' | 'thisYear';
export interface FilterCondition { op: FilterOp; value?: string | number | boolean | null; value2?: string | number | null; values?: string[] }
export interface ColumnFilter {
  /** Allowed display texts ('' = blanks). */
  values?: string[];
  conditions?: FilterCondition[]; join?: 'and' | 'or';
  top?: { n: number; percent?: boolean; bottom?: boolean };
  average?: 'above' | 'below';
  /** Match fill or font colour. */
  color?: { kind: 'bg' | 'font'; color: string | null };
}
export interface SortKey { col: number; desc?: boolean; by?: 'value' | 'bg' | 'font'; color?: string; /** Custom list order. */ list?: string[] }
export interface AutoFilter { ref: Range; /** Keyed by column offset from ref.c1. */ cols: Record<number, ColumnFilter>; sort?: SortKey[] }

export type ViewType = 'grid' | 'kanban' | 'gallery' | 'calendar' | 'form' | 'timeline';
export interface ViewFilter { column: string; cond: FilterCondition }
export interface ViewFilterGroup { join: 'and' | 'or'; items: (ViewFilter | ViewFilterGroup)[] }
export interface TableView {
  id: string; name: string; type: ViewType;
  filter?: ViewFilterGroup; sorts?: { column: string; desc?: boolean }[]; groupBy?: { column: string; desc?: boolean }[];
  hidden?: string[]; order?: string[]; widths?: Record<string, number>; rowHeight?: 'short' | 'medium' | 'tall' | 'extra';
  /** kanban stack column / calendar date column / timeline start and end / cover image column. */
  stackBy?: string; dateColumn?: string; endColumn?: string; cover?: string; coverFit?: 'cover' | 'contain';
  colorBy?: string; collapsed?: string[]; form?: { title?: string; description?: string; fields?: string[]; required?: string[]; submitLabel?: string; thanks?: string };
  summaries?: Record<string, string>;
}
export interface Table {
  id: string; name: string;
  /** Includes the header row and totals row when shown. */
  ref: Range; header: boolean; totals: boolean; columns: TableColumn[];
  /** OOXML name, e.g. TableStyleMedium2. */
  style?: string; banded?: boolean; bandedCols?: boolean; firstCol?: boolean; lastCol?: boolean;
  filter?: AutoFilter | null; views?: TableView[];
}

export type CfOp = 'gt' | 'gte' | 'lt' | 'lte' | 'eq' | 'ne' | 'between' | 'notBetween';
export type CfPoint = { type: 'min' | 'max' | 'num' | 'percent' | 'percentile' | 'formula' | 'auto'; value?: string | number; color?: string; gte?: boolean };
export type CfRuleBody =
  | { type: 'cell'; op: CfOp; f1: string; f2?: string }
  | { type: 'text'; op: 'contains' | 'notContains' | 'begins' | 'ends'; text: string }
  | { type: 'date'; period: 'yesterday' | 'today' | 'tomorrow' | 'last7Days' | 'lastWeek' | 'thisWeek' | 'nextWeek' | 'lastMonth' | 'thisMonth' | 'nextMonth' }
  | { type: 'blank' | 'notBlank' | 'error' | 'notError' | 'duplicate' | 'unique' }
  | { type: 'top'; n: number; percent?: boolean; bottom?: boolean }
  | { type: 'average'; op: 'above' | 'below' | 'aboveEq' | 'belowEq'; stdDev?: number }
  | { type: 'formula'; formula: string }
  | { type: 'scale'; points: CfPoint[] }
  | { type: 'bar'; color: string; min?: CfPoint; max?: CfPoint; gradient?: boolean; showValue?: boolean; negativeColor?: string }
  | { type: 'icons'; set: string; points?: CfPoint[]; reverse?: boolean; showValue?: boolean };
/** Formulas are relative to the top-left cell of the first range. Earlier rules win. */
export type CfRule = CfRuleBody & { id: string; ranges: Range[]; style?: StylePatch; stop?: boolean };

export interface Validation {
  id: string; ranges: Range[];
  type: 'any' | 'whole' | 'decimal' | 'list' | 'date' | 'time' | 'length' | 'custom';
  op?: CfOp;
  /** Formula text without `=`; for lists either a reference/formula or comma separated items in quotes. */
  f1?: string; f2?: string;
  allowBlank?: boolean; dropdown?: boolean; showError?: boolean; errorStyle?: 'stop' | 'warning' | 'information'; errorTitle?: string; error?: string;
  showPrompt?: boolean; promptTitle?: string; prompt?: string;
}

/** Position anchored to a cell with pixel offsets (at 100% zoom). */
export interface Anchor { r: number; c: number; dx: number; dy: number; w: number; h: number }
export type ChartType = 'column' | 'columnStacked' | 'column100' | 'bar' | 'barStacked' | 'bar100' | 'line' | 'lineStacked' | 'line100' | 'lineSmooth' | 'area' | 'areaStacked' | 'area100'
  | 'pie' | 'doughnut' | 'scatter' | 'scatterLine' | 'bubble' | 'radar' | 'radarFilled' | 'combo' | 'waterfall' | 'funnel' | 'treemap' | 'histogram' | 'boxplot' | 'candlestick' | 'heatmap' | 'gauge';
export interface ChartSeries {
  /** Reference texts such as `Sheet1!$B$1`, or a literal name. */
  name?: string; values: string; categories?: string; sizes?: string;
  color?: string; type?: 'column' | 'line' | 'area' | 'scatter'; secondary?: boolean; trendline?: 'linear' | 'exponential' | 'polynomial' | 'movingAverage' | 'logarithmic' | 'power'; /** Order of a polynomial trendline (2 to 6), or periods of a moving average; 2 when missing. */ trendN?: number; labels?: boolean; marker?: boolean; smooth?: boolean;
}
export interface AxisOptions { title?: string; min?: number; max?: number; format?: string; gridlines?: boolean; hidden?: boolean; log?: boolean; reverse?: boolean }
export interface ChartSpec {
  type: ChartType; series: ChartSeries[]; title?: string; subtitle?: string;
  legend?: 'top' | 'right' | 'bottom' | 'left' | 'none'; xAxis?: AxisOptions; yAxis?: AxisOptions; y2Axis?: AxisOptions;
  labels?: boolean; palette?: string[]; background?: string; doughnutHole?: number; /** Combo charts: put the columns (or the areas, without columns) on top of each other. */ stack?: 'stacked' | 'percent';
  /** Source range used by the chart editor, when the series were derived from one. */
  source?: string; seriesIn?: 'rows' | 'cols';
}
export type Drawing = { id: string; anchor: Anchor; name?: string; z?: number; alt?: string; /** Address opened by a click; `#Sheet2!A1` for a place in the workbook. */ link?: string; /** Pictures and shapes: degrees clockwise, and mirroring. */ rot?: number; flipH?: boolean; flipV?: boolean } & (
  | { kind: 'chart'; chart: ChartSpec }
  | { kind: 'image'; src: string; /** Parts cut off at the left, top, right and bottom, from 0 to 1. */ crop?: [number, number, number, number] }
  | { kind: 'shape'; shape: 'rect' | 'roundRect' | 'ellipse' | 'line' | 'arrow' | 'text'; text?: string; fill?: string; stroke?: string; strokeWidth?: number; style?: Style }
  | { kind: 'slicer'; slicer: SlicerSpec }
);
/** Buttons that filter one field of a table, or of PivotTables. */
export interface SlicerSpec { /** Table id. */ table?: string; /** Ids of the PivotTables it filters. */ pivots?: string[]; /** Column id of a table, or source column header of a PivotTable. */ field: string; title?: string; /** Buttons side by side. */ columns?: number }
export interface Sparkline { id: string; r: number; c: number; /** Reference text. */ data: string; type: 'line' | 'column' | 'winLoss'; color?: string; negativeColor?: string; markers?: boolean; high?: boolean; low?: boolean; first?: boolean; last?: boolean; negative?: boolean }

export type PivotAgg = 'sum' | 'count' | 'average' | 'max' | 'min' | 'product' | 'countNums' | 'stdDev' | 'stdDevP' | 'var' | 'varP' | 'countUnique' | 'median';
export interface PivotField { /** Source column header. */ field: string; group?: 'years' | 'quarters' | 'months' | 'days' | { step: number; start?: number }; sort?: 'asc' | 'desc' | { by: number; desc?: boolean }; subtotal?: boolean; collapsed?: string[] }
export interface PivotValue { field: string; agg: PivotAgg; name?: string; nf?: string; showAs?: 'normal' | 'percentOfGrand' | 'percentOfRow' | 'percentOfCol' | 'runningTotal' | 'rank' | 'difference'; /** Field along which a running total, rank or difference goes. */ base?: string }
export interface Pivot {
  id: string; name: string; /** Source reference or table name. */ source: string; r: number; c: number;
  rows: PivotField[]; cols: PivotField[]; values: PivotValue[]; filters: { field: string; values: string[] | null }[];
  layout?: 'compact' | 'tabular'; grandRows?: boolean; grandCols?: boolean; style?: string;
  /** Filters set by slicers. They are not shown above the table. */
  slices?: { field: string; values: string[] }[];
  /** Calculated fields: formulas over the sums of source fields, e.g. `=Profit/Sales` or `='Unit price'*Units`. Use them in `values`. */
  calcs?: { name: string; formula: string }[];
  /** Formatting put on its cells, kept when it is refreshed. Lines are named by their items. A null style brings back the standard look. */
  formats?: { rows: string[]; cols: string[]; style: StylePatch | null }[];
  /** Extent of the last rendering, cleared on refresh. */
  extent?: Range;
}
export interface Protection {
  /** Salted SHA-256 hex digest, or legacy hash imported from a file. */
  hash?: string; salt?: string;
  allow?: Partial<Record<'selectLocked' | 'selectUnlocked' | 'formatCells' | 'formatCols' | 'formatRows' | 'insertCols' | 'insertRows' | 'insertLinks' | 'deleteCols' | 'deleteRows' | 'sort' | 'filter' | 'pivot' | 'objects', boolean>>;
}
/** Sheet-level state. Every value is replaced wholesale, never mutated, so undo can keep references. */
export interface SheetMeta {
  name: string; hidden?: boolean | 'very'; tabColor?: string;
  merges: Range[]; freeze: { r: number; c: number };
  cf: CfRule[]; dv: Validation[]; tables: Table[]; filter: AutoFilter | null;
  drawings: Drawing[]; sparklines: Sparkline[]; pivots: Pivot[];
  protection?: Protection | null; gridlines: boolean; headings: boolean; zoom: number; showFormulas?: boolean; showZeros?: boolean; rtl?: boolean;
  defaultRowHeight: number; defaultColWidth: number;
  /** Picture behind the cells. */ background?: { src: string; strength?: number };
  summaryBelow?: boolean; summaryRight?: boolean;
  print?: { orientation?: 'portrait' | 'landscape'; paper?: number; area?: Range; titleRows?: [number, number]; titleCols?: [number, number]; scale?: number; fitWidth?: number; fitHeight?: number; gridlines?: boolean; headings?: boolean; margins?: { l: number; r: number; t: number; b: number; /** Distance of the header and the footer from the edge. */ header?: number; footer?: number }; header?: string; footer?: string; breaks?: number[];
    /** Print areas after the first one; each starts a new page. */ areas?: Range[]; /** Columns that start a new page. */ colBreaks?: number[];
    centerH?: boolean; centerV?: boolean; /** Print pages to the right before those below. */ over?: boolean; /** Number of the first page. */ firstPage?: number; blackWhite?: boolean;
    /** Another header and footer on the first page, or on even pages. */ first?: { header?: string; footer?: string }; even?: { header?: string; footer?: string } };
}
export interface DefinedName { name: string; /** Formula text without `=`. */ ref: string; /** Sheet id for sheet-scoped names. */ scope?: number; comment?: string; hidden?: boolean }
export interface WorkbookMeta {
  names: DefinedName[]; users: UserInfo[];
  calc: { mode: 'auto' | 'manual'; iterate?: boolean; maxIterations?: number; maxChange?: number };
  props?: { title?: string; author?: string; created?: string; modified?: string };
  /** Theme colours in OOXML order: lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink. */
  theme?: string[];
  /** Look of the spreadsheet: the name of a theme, or a theme. See `setTheme`. */
  design?: ThemeChoice;
  protected?: { hash?: string; salt?: string } | null;
  /** Id of the sheet shown when the workbook opens. */
  active?: number;
}
