import { readdirSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import '../../src/react/commands.js';
import '../../src/react/files.js';
import { COMMANDS } from '../../src/react/controller.js';

const files = (d: string): string[] => readdirSync(d, { withFileTypes: true }).flatMap((f) => (f.isDirectory() ? files(`${d}/${f.name}`) : /\.tsx?$/.test(f.name) ? [`${d}/${f.name}`] : []));
describe('commands', () => {
  it('every command the interface calls exists', () => {
    const missing = new Set<string>(); let n = 0;
    for (const f of files('src/react')) for (const m of readFileSync(f, 'utf8').matchAll(/(?:\bexec|\bx|\bgo)\(\s*(?:[\w.!]+ \? )?'([a-zA-Z]+)'(?: : '([a-zA-Z]+)')?/g)) for (const k of [m[1], m[2]]) if (k) { n++; if (!COMMANDS[k]) missing.add(`${k} (${f})`); }
    expect(n).toBeGreaterThan(200); expect([...missing]).toEqual([]);
  });
});
