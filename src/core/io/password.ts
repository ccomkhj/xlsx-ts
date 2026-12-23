/**
 * Sheet/workbook protection passwords as found in files. Imported hashes are kept as `<algorithm>:<spinCount>:<base64>`
 * (salt in base64 next to it), or as the four hex digits of the legacy 16-bit verifier.
 */
export function legacyPasswordHash(pw: string): string {
  let h = 0;
  for (let i = pw.length - 1; i >= 0; i--) h = (((h >> 14) & 1) | ((h << 1) & 0x7fff)) ^ (pw.charCodeAt(i) & 0xff);
  h = (((h >> 14) & 1) | ((h << 1) & 0x7fff)) ^ pw.length ^ 0xce4b;
  return h.toString(16).toUpperCase().padStart(4, '0');
}
export const isImportedHash = (hash: string) => /^[0-9A-Fa-f]{4}$/.test(hash) || /^[\w-]+:\d+:/.test(hash);

export const fromBase64 = (s: string): Uint8Array => { const b = atob(s.replace(/\s+/g, '')), o = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) o[i] = b.charCodeAt(i); return o; };
export function toBase64(b: Uint8Array): string {
  const parts: string[] = [];
  for (let i = 0; i < b.length; i += 0x6000) parts.push(btoa(String.fromCharCode(...b.subarray(i, i + 0x6000))));
  return parts.join('');
}
/** Hash in the format above, using the ISO 29500 algorithm: H(salt + utf16le(password)), then `spin` rounds of H(previous + counter). */
export async function filePasswordHash(pw: string, salt: string, algorithm = 'SHA-512', spin = 100000): Promise<string> {
  const s = fromBase64(salt), p = new Uint8Array(s.length + pw.length * 2);
  p.set(s);
  for (let i = 0; i < pw.length; i++) { const c = pw.charCodeAt(i); p[s.length + 2 * i] = c & 255; p[s.length + 2 * i + 1] = c >> 8; }
  const digest = async (d: Uint8Array) => new Uint8Array(await globalThis.crypto.subtle.digest(algorithm, d as unknown as ArrayBuffer));
  let h = await digest(p);
  const buf = new Uint8Array(h.length + 4), view = new DataView(buf.buffer);
  for (let i = 0; i < spin; i++) { buf.set(h); view.setUint32(h.length, i, true); h = await digest(buf); }
  return `${algorithm}:${spin}:${toBase64(h)}`;
}
/** Check a password against an imported hash. */
export async function verifyFilePassword(pw: string, p: { hash?: string; salt?: string }): Promise<boolean> {
  if (!p.hash) return true;
  if (/^[0-9A-Fa-f]{4}$/.test(p.hash)) return legacyPasswordHash(pw) === p.hash.toUpperCase();
  const m = /^([\w-]+):(\d+):(.+)$/.exec(p.hash);
  if (!m || +m[2] > 10_000_000) return false;
  try { return (await filePasswordHash(pw, p.salt ?? '', m[1], +m[2])) === p.hash; } catch { return false; }
}
