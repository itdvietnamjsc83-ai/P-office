/* Đọc tệp ghép (Compound File Binary – định dạng vỏ của .xls/.doc/.ppt Office 97–2003).
   Chỉ đọc: thư mục các luồng (stream) và nội dung từng luồng. */

export interface CfbEntry { name: string; type: number; start: number; size: number; left: number; right: number; child: number }
export interface Cfb {
  entries: CfbEntry[]; read: (name: string) => Uint8Array | undefined; paths: () => string[]; readPath: (path: string) => Uint8Array | undefined;
  /** mọi luồng kèm đường dẫn giữ nguyên chữ hoa/thường (để ghi lại tệp ghép sau khi giải mã) */
  streams: () => { path: string; data: Uint8Array }[];
}

const SIG = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
export const isCfb = (b: Uint8Array) => b.length >= 8 && SIG.every((x, i) => b[i] === x);

export function readCfb(buf: ArrayBuffer | Uint8Array): Cfb {
  const b = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  if (b.length < 512 || !isCfb(b)) throw new Error('Không phải tệp Office 97–2003 (thiếu chữ ký tệp ghép).');
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const u32 = (o: number) => dv.getUint32(o, true), u16 = (o: number) => dv.getUint16(o, true);
  const ss = 1 << u16(0x1e), mss = 1 << u16(0x20);
  const nFat = u32(0x2c), dirStart = u32(0x30), cutoff = u32(0x38), miniFatStart = u32(0x3c), nMiniFat = u32(0x40);
  let difat = u32(0x44), nDifat = u32(0x48);
  const off = (sec: number) => (sec + 1) * ss;
  // các sector của bảng FAT: 109 mục trong đầu tệp + chuỗi sector DIFAT
  const fatSecs: number[] = [];
  for (let i = 0; i < 109 && fatSecs.length < nFat; i++) { const s = u32(0x4c + i * 4); if (s < 0xfffffffa) fatSecs.push(s); }
  const per = ss / 4;
  while (nDifat-- > 0 && difat < 0xfffffffa && fatSecs.length < nFat) {
    const o = off(difat); if (o + ss > b.length) break;
    for (let i = 0; i < per - 1 && fatSecs.length < nFat; i++) { const s = u32(o + i * 4); if (s < 0xfffffffa) fatSecs.push(s); }
    difat = u32(o + (per - 1) * 4);
  }
  const fat = new Uint32Array(fatSecs.length * per);
  fatSecs.forEach((s, k) => { const o = off(s); for (let i = 0; i < per && o + i * 4 + 4 <= b.length; i++) fat[k * per + i] = u32(o + i * 4); });
  const chain = (start: number, table: Uint32Array) => {
    const out: number[] = []; const seen = new Set<number>();
    for (let s = start; s < 0xfffffffa && s < table.length && !seen.has(s); s = table[s]) { seen.add(s); out.push(s); }
    return out;
  };
  const readBig = (start: number, size: number) => {
    const secs = chain(start, fat); const out = new Uint8Array(size ?? secs.length * ss);
    let p = 0;
    for (const s of secs) { if (p >= out.length) break; const o = off(s); const n = Math.min(ss, out.length - p, b.length - o); if (n <= 0) break; out.set(b.subarray(o, o + n), p); p += n; }
    return out;
  };
  // thư mục
  const dirSecs = chain(dirStart, fat);
  const dir = new Uint8Array(dirSecs.length * ss);
  dirSecs.forEach((s, i) => { const o = off(s); dir.set(b.subarray(o, Math.min(o + ss, b.length)), i * ss); });
  const ddv = new DataView(dir.buffer);
  const entries: CfbEntry[] = [];
  for (let o = 0; o + 128 <= dir.length; o += 128) {
    const nl = ddv.getUint16(o + 64, true);
    let name = ''; for (let i = 0; i < Math.max(0, nl / 2 - 1) && i < 32; i++) name += String.fromCharCode(ddv.getUint16(o + i * 2, true));
    entries.push({ name, type: dir[o + 66], left: ddv.getInt32(o + 68, true), right: ddv.getInt32(o + 72, true), child: ddv.getInt32(o + 76, true), start: ddv.getUint32(o + 116, true), size: ddv.getUint32(o + 120, true) });
  }
  const root = entries[0];
  // luồng nhỏ (< cutoff byte) nằm trong luồng mini của mục gốc
  let mini: Uint8Array | undefined, miniFat: Uint32Array | undefined;
  const readEntry = (e: CfbEntry): Uint8Array => {
    if (e.size >= cutoff || e.type === 5) return readBig(e.start, e.size);
    if (!mini) {
      mini = readBig(root.start, root.size);
      const mf = nMiniFat ? readBig(miniFatStart, nMiniFat * ss) : new Uint8Array(0);
      miniFat = new Uint32Array(mf.buffer, mf.byteOffset, mf.length >> 2);
    }
    const secs = chain(e.start, miniFat!); const out = new Uint8Array(e.size); let p = 0;
    for (const s of secs) { if (p >= out.length) break; const o = s * mss; const n = Math.min(mss, out.length - p); out.set(mini.subarray(o, o + n), p); p += n; }
    return out;
  };
  // đường dẫn đầy đủ (Storage/Stream) theo cây đỏ-đen của thư mục
  const pathMap = new Map<string, CfbEntry>();
  const orig: [string, CfbEntry][] = [];
  const walk = (i: number, prefix: string, seen: Set<number>) => {
    if (i < 0 || i >= entries.length || seen.has(i)) return; seen.add(i);
    const e = entries[i];
    walk(e.left, prefix, seen); walk(e.right, prefix, seen);
    const p = prefix + e.name; pathMap.set(p.toLowerCase(), e); orig.push([p, e]);
    if (e.type === 1 || e.type === 5) walk(e.child, p + '/', seen);
  };
  if (root) walk(root.child, '', new Set([0]));
  return {
    entries,
    read: (name) => { const e = entries.find((x) => x.type === 2 && x.name.toLowerCase() === name.toLowerCase()); return e ? readEntry(e) : undefined; },
    paths: () => Array.from(pathMap.keys()),
    readPath: (p) => { const e = pathMap.get(p.toLowerCase()); return e && e.type === 2 ? readEntry(e) : undefined; },
    streams: () => orig.filter(([, e]) => e.type === 2).map(([path, e]) => ({ path, data: readEntry(e) })),
  };
}
