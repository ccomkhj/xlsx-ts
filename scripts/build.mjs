// Builds dist/: ESM with shared chunks, one CommonJS bundle behind thin entry points, and declarations for both.
import { build } from 'esbuild';
import { execFileSync } from 'node:child_process';
import { cpSync, mkdirSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { gzipSync } from 'node:zlib';

rmSync('dist', { recursive: true, force: true });
const common = { bundle: true, platform: 'neutral', mainFields: ['module', 'main'], target: 'es2022', jsx: 'automatic', external: ['react', 'react-dom', 'react-dom/client', 'react/jsx-runtime', 'fflate'], legalComments: 'none', charset: 'utf8', logLevel: 'warning' };
await build({ ...common, entryPoints: { index: 'src/index.ts', core: 'src/core.ts', grid: 'src/grid.ts' }, format: 'esm', splitting: true, outdir: 'dist', chunkNames: 'chunks/[name]-[hash]' });
for (const f of ['index', 'grid']) writeFileSync(`dist/${f}.js`, '"use client";\n' + readFileSync(`dist/${f}.js`, 'utf8'));

// The CommonJS entries share one engine, so a Workbook made with "/core" works in the component. React loads only with the main entry.
await build({ ...common, stdin: { contents: "export * as core from './src/core.ts'; export const ui = () => require('./src/index.ts'); export const grid = () => require('./src/grid.ts');", resolveDir: '.', loader: 'ts' }, format: 'cjs', outfile: 'dist/cjs/bundle.js' });
writeFileSync('dist/cjs/package.json', '{ "type": "commonjs" }\n');
writeFileSync('dist/cjs/index.js', '"use client";\nmodule.exports = require("./bundle.js").ui();\n');
writeFileSync('dist/cjs/grid.js', '"use client";\nmodule.exports = require("./bundle.js").grid();\n');
writeFileSync('dist/cjs/core.js', 'module.exports = require("./bundle.js").core;\n');

execFileSync('npx', ['tsc', '-p', 'tsconfig.build.json'], { stdio: 'inherit' });
mkdirSync('dist/cjs', { recursive: true });
for (const f of readdirSync('dist/types', { recursive: true })) { const p = `dist/types/${f}`; if (!statSync(p).isFile()) continue; cpSync(p, `dist/${f}`); cpSync(p, `dist/cjs/${f}`); }
rmSync('dist/types', { recursive: true });

const files = readdirSync('dist', { recursive: true }).filter((f) => /\.js$/.test(f) && !String(f).startsWith('cjs'));
for (const f of files) { const b = readFileSync('dist/' + f); console.log(String(f).padEnd(34), (b.length / 1024).toFixed(0).padStart(6), 'kB', (gzipSync(b).length / 1024).toFixed(0).padStart(6), 'kB gzip'); }
