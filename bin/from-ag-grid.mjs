#!/usr/bin/env node
// Moves React code from AG Grid to @ccomkhj/xlsx-ts/grid. Column definitions, events and API calls keep their names, so what changes is imports, themes and module registration.
import { readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { join, relative } from 'node:path';

const TARGET = '@ccomkhj/xlsx-ts/grid', RENAMED = { AgGridReact: 'DataGrid', AgGridReactProps: 'DataGridProps' };
const GONE = /^(theme(Quartz|Alpine|Balham|Material)|ModuleRegistry|LicenseManager|\w+Module)$/;
/** What the grid has no counterpart for. A file that uses one stays as it is. */
const UNSUPPORTED = [[/\browModelType\b/, 'another row model than client-side'], [/\bserverSideDatasource\b/, 'server-side rows'], [/\bsideBar\b/, 'the side bar'], [/\bpagination(PageSize|AutoPageSize)?(=|:|\s*\/?>)/, 'pagination'], [/\bmasterDetail\b/, 'master and detail'], [/\btreeData\b/, 'tree data'], [/\benableCharts\b/, 'charts in the grid'], [/\bfilter:\s*["']ag|\bfloatingFilter\b/, 'column filters'], [/\bfullWidthCellRenderer\b|\bisFullWidthRow\b/, 'full-width rows']];
const LOOK = [[/\.ag-[\w-]+/, 'it styles or finds AG Grid class names (.ag-…)'], [/\bgetDataAsExcel\s*\(/, 'getDataAsExcel now returns a promise'], [/AgGridReact/, 'AgGridReact is still named somewhere']];

export function migrate(source) {
  if (!/["']ag-grid-(community|enterprise|react)(\/[^"']*)?["']/.test(source)) return null;
  const blocked = UNSUPPORTED.filter(([r]) => r.test(source)).map(([, why]) => why); if (blocked.length) return { blocked };
  let s = source, first = -1; const names = new Map(), aside = new Set();
  s = s.replace(/^import\s+["']ag-grid-[^"']+["'];?[ \t]*\n/gm, ''); // style sheets
  s = s.replace(/^import\s+(type\s+)?\{([^}]*)\}\s+from\s+["']ag-grid-(?:community|enterprise|react)["'];?[ \t]*\n/gm, (_, type, list, at) => {
    if (first < 0) first = at; for (const part of list.split(',').map((x) => x.trim()).filter(Boolean)) { const m = /^(type\s+)?(\w+)(?:\s+as\s+(\w+))?$/.exec(part); if (!m) continue; const [, own, name, as] = m; if (GONE.test(name)) { aside.add(as ?? name); continue; } const to = RENAMED[name] ?? name, key = as ? `${to} as ${as}` : to; names.set(key, (names.get(key) ?? true) && !!(type || own)); } return '';
  });
  const code = (f) => { s = f(s); };
  if (/\b(useRef|Ref|RefObject|MutableRefObject|ForwardedRef)<AgGridReact\b/.test(s)) { code((x) => x.replace(/\b(useRef|Ref|RefObject|MutableRefObject|ForwardedRef)<AgGridReact\b/g, '$1<DataGridRef')); names.set('DataGridRef', true); }
  code((x) => x.replace(/\bAgGridReactProps\b/g, 'DataGridProps').replace(/(<\/?)AgGridReact\b/g, '$1DataGrid'));
  code((x) => x.replace(/^(\s*(?:export\s+)?const\s+\w+)(\s*=\s*)theme(?:Quartz|Alpine|Balham|Material)\s*\.withParams\(\s*(\{[\s\S]*?\n?\})\s*\)/gm, (_, head, eq, body) => { names.set('GridTheme', true); return `${head}: GridTheme${eq}${body}`; }).replace(/\btheme(?:Quartz|Alpine|Balham|Material)\s*\.withParams\(/g, '(').replace(/\btheme(?:Quartz|Alpine|Balham|Material)\b/g, '{}'));
  code((x) => x.replace(/^[ \t]*ModuleRegistry\.registerModules\(\[[^\]]*\]\);?[ \t]*\n/gm, '').replace(/^[ \t]*LicenseManager\.setLicenseKey\([\s\S]*?\);?[ \t]*\n/gm, ''));
  code((x) => x.replace(/^(?:export\s+)?const\s+(\w+)\s*=\s*\[(\s*\w+Module\s*,?)+\s*\](?:\s*as const)?;?[ \t]*\n\n?/gm, (_, n) => { aside.add(n); return ''; }).replace(/\n?[ \t]*\bmodules=\{(?:\w+|\[[^\]]*\])\}/g, ''));
  if (names.size) { const list = [...names].sort(([a, x], [b, y]) => Number(x) - Number(y) || a.localeCompare(b)), all = list.every(([, t]) => t), body = list.map(([n, t]) => (t && !all ? `type ${n}` : n)), one = `import ${all ? 'type ' : ''}{ ${body.join(', ')} } from "${TARGET}";\n`; const text = one.length <= 81 ? one : `import ${all ? 'type ' : ''}{\n${body.map((b) => `  ${b},\n`).join('')}} from "${TARGET}";\n`; s = s.slice(0, first) + text + s.slice(first); }
  const left = [...aside].filter((n) => new RegExp(`\\b${n}\\b`).test(s)); return { code: s, look: [...LOOK.filter(([r]) => r.test(s)).map(([, why]) => why), ...left.map((n) => `${n} has no counterpart and is still used`)] };
}

const files = (p) => (statSync(p).isDirectory() ? readdirSync(p).filter((x) => x !== 'node_modules' && !x.startsWith('.')).flatMap((x) => files(join(p, x))) : /\.[cm]?[jt]sx?$/.test(p) ? [p] : []);
if (process.argv[1] && import.meta.url.endsWith(process.argv[1].split(/[\\/]/).pop().replace(/^xlsx-ts-from-ag-grid$/, 'from-ag-grid.mjs'))) {
  const args = process.argv.slice(2), dry = args.includes('--dry'), paths = args.filter((a) => !a.startsWith('-')); if (!paths.length) { console.log('Usage: xlsx-ts-from-ag-grid [--dry] <file or folder> …\n  --dry  only say what would change'); process.exit(1); }
  let done = 0, kept = 0, look = 0; for (const f of paths.flatMap(files)) { const r = migrate(readFileSync(f, 'utf8')); if (!r) continue; const name = relative(process.cwd(), f); if (r.blocked) { kept++; console.log(`kept     ${name}: uses ${r.blocked.join(', ')}`); continue; } done++; if (!dry) writeFileSync(f, r.code); if (r.look.length) { look++; console.log(`look at  ${name}: ${r.look.join('; ')}`); } }
  console.log(`${dry ? 'Would move' : 'Moved'} ${done} file${done === 1 ? '' : 's'}, kept ${kept} on AG Grid, ${look} to look at. Next: run your formatter and type checker.`);
}
