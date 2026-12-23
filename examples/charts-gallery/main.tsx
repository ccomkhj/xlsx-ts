import { createRoot } from 'react-dom/client';
import { ChartView, chartToSvgString } from '../../src/react/charts/ChartView.js';
import { drawSparkline } from '../../src/react/charts/sparkline.js';
import type { Sparkline } from '../../src/core/model.js';
import { examples } from './data.js';

// ?theme=dark &w=480&h=300 &only=column,bar &still=1 &svg=1 (string export)
const q = new URLSearchParams(location.search), theme = q.get('theme') === 'dark' ? 'dark' : 'light', w = +(q.get('w') ?? 480), h = +(q.get('h') ?? 300), only = q.get('only')?.split(',');
if (theme === 'dark') document.body.classList.add('dark');
const list = Object.entries(examples).filter(([k]) => !only || only.includes(k)).map(([k, f]) => [k, f()] as const);
const sparks: [Partial<Sparkline>, (number | null)[]][] = [
  [{ type: 'line' }, [3, 5, 4, 7, 6, 9, 8]], [{ type: 'line', high: true, low: true, last: true }, [3, 5, -2, 7, null, 9, 8, 4]], [{ type: 'line', markers: true }, [1, 2, 4, 3, 6]],
  [{ type: 'column' }, [3, 5, -2, 7, 6, -4, 8]], [{ type: 'column', high: true }, [3, 5, 2, 7, 6, 4, 8]], [{ type: 'winLoss' }, [1, -1, 1, 1, -1, 0, 1]], [{ type: 'line' }, Array.from({ length: 3000 }, (_, i) => Math.sin(i / 90) * 10 + Math.sin(i * 7.3) * 3)]];
function Sparks() {
  return <canvas width={sparks.length * 280} height={52} style={{ width: sparks.length * 140, height: 26, background: theme === 'dark' ? '#191919' : '#fff' }} ref={(c) => { const g = c?.getContext('2d'); if (!g) return; g.setTransform(2, 0, 0, 2, 0, 0); g.clearRect(0, 0, 9999, 99); sparks.forEach(([s, v], i) => drawSparkline(g, { id: '', r: 0, c: 0, data: '', type: 'line', ...s }, v, i * 140 + 4, 3, 130, 20)); }} />;
}
createRoot(document.getElementById('root')!).render(<>
  {list.map(([k, { chart, spec }]) => <div className="card" key={k} data-chart={k}>{q.get('svg') ? <img alt={k} src={'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(chartToSvgString(chart, spec, w, h, theme))} /> : <ChartView chart={chart} spec={spec} width={w} height={h} theme={theme} animate={!q.get('still')} />}</div>)}
  {only ? null : <Sparks />}
</>);
