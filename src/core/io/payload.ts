import type { ErrorCode } from '../errors.js';
import type { Attachment, AutoFilter, CellExtra, CfRule, DefinedName, Drawing, Pivot, Protection, SheetMeta, Table, TableColumn, TableView, UserInfo, Validation } from '../model.js';
import type { ThemeChoice } from '../themes.js';

/**
 * What Excel has no place for, stored as JSON inside a customXml part. Excel keeps such parts when it saves the
 * file again, so entries tied to cells carry the text the cell showed, letting the reader notice moved cells.
 */
export interface Payload { v: 1; design?: ThemeChoice; users?: UserInfo[]; /** Names whose definition cannot be stored; `scope` is a sheet index. */ names?: DefinedName[]; protected?: { hash?: string; salt?: string }; sheets: SheetPayload[] }
export interface SheetPayload {
  name: string;
  /** row, column, extras without a native form, text shown in the cell, true when that text stands in for an empty cell. */
  x?: [number, number, Partial<CellExtra> & { files?: Attachment[] }, string, boolean][];
  /** Texts beyond Excel's 32767 character limit. */
  long?: [number, number, string][];
  /** Formulas Excel would reject; their value is stored instead. */
  fx?: [number, number, string][];
  /** Error values unknown to the file format. */
  errs?: [number, number, ErrorCode][];
  tables?: { id: string; name: string; columns: Pick<TableColumn, 'id' | 'name' | 'type' | 'options' | 'description'>[]; views?: TableView[]; filter?: AutoFilter | null; native: boolean; table?: Table }[];
  background?: SheetMeta['background'];
  pivots?: Pivot[]; filter?: AutoFilter; protection?: Protection;
  /** Position in the list and original, for items whose native form is only an approximation. */
  drawings?: [number, Drawing][]; cf?: [number, CfRule][]; dv?: [number, Validation][];
}
export const PAYLOAD_NS = 'https://github.com/ccomkhj/xlsx-ts/payload/1';
/** Application name in docProps/app.xml; present only while no other program has saved the file. */
export const APP_NAME = 'xlsx-ts';

export const colWidthToPx = (w: number) => Math.trunc(((256 * w + 18) / 256) * 7);
export const pxToColWidth = (px: number) => Math.trunc((px / 7) * 256) / 256;
export const EMU = 9525;
/** x14-only icon sets need the extension list. */
export const ICONS_X14 = new Set(['3Stars', '3Triangles', '5Boxes']);
export const ICONS = new Set(['3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters']);
export const defaultIconPoints = (n: number) => (n === 5 ? [0, 20, 40, 60, 80] : n === 4 ? [0, 25, 50, 75] : [0, 33, 67]);
