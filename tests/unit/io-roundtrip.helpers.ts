import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
/** Repack a file after editing its text parts, e.g. to pose as another application. */
export function edit(file: Uint8Array, fn: (parts: Record<string, string>) => void): Uint8Array {
  const z = unzipSync(file), t: Record<string, string> = {};
  for (const k of Object.keys(z)) if (/\.(xml|rels|vml)$/.test(k)) t[k] = strFromU8(z[k]);
  const before = Object.keys(t);
  fn(t);
  for (const k of before) if (!(k in t)) delete z[k];
  for (const k of Object.keys(t)) z[k] = strToU8(t[k]);
  return zipSync(z);
}
