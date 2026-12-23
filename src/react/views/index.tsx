import type { ComponentType } from 'react';
import type { Table, TableView, ViewType } from '../../core/model.js';
import { viewOf } from '../commands.js';
import { addCss } from '../styles.js';
import { useCtl } from '../ui.js';
import { CalendarView, FormView, Gallery, Kanban, Timeline } from './boards.js';
import { RecordGrid } from './RecordGrid.js';
import { VIEW_CSS } from './css.js';

addCss(VIEW_CSS);
const V: Record<ViewType, ComponentType<{ t: Table; v: TableView }>> = { grid: RecordGrid, kanban: Kanban, gallery: Gallery, calendar: CalendarView, timeline: Timeline, form: FormView };
export function ViewArea() { const c = useCtl(), x = viewOf(c); if (!x) return null; const C = V[x.view.type]; return <div className="xts-view" data-view={x.view.type}><C key={x.view.id} t={x.table} v={x.view} /></div>; }
export { ViewBar } from './ViewBar.js';
export { FileViewer, RecordDialog } from './record.js';
