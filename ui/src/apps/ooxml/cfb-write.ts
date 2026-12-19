/* Ghi tệp ghép (Compound File Binary v3, sector 512 byte) – vỏ của tệp Office có mật khẩu
   (EncryptionInfo + EncryptedPackage + \x06DataSpaces) và của tệp 97–2003 sau khi giải mã.
   Luồng nhỏ hơn 4096 byte nằm trong luồng mini của mục gốc như quy định; cây thư mục là cây đỏ-đen hợp lệ. */

export interface CfbFile { path: string; data: Uint8Array }

const FREE = 0xffffffff, END = 0xfffffffe, FATSECT = 0xfffffffd, DIFSECT = 0xfffffffc, NOSTREAM = 0xffffffff;
const SS = 512, MSS = 64, CUTOFF = 4096;

interface Node { name: string; type: 1 | 2 | 5; data?: Uint8Array; kids: Node[]; id: number; left: number; right: number; child: number; red: boolean; start: number; size: number }

/** thứ tự tên trong cây thư mục: tên ngắn trước, cùng độ dài thì so chữ hoa */
const cmpName = (a: string, b: string) => {
  if (a.length !== b.length) return a.length - b.length;
  const A = a.toUpperCase(), B = b.toUpperCase();
  return A < B ? -1 : A > B ? 1 : 0;
};

export function writeCfb(files: CfbFile[]): Uint8Array {
  const root: Node = { name: 'Root Entry', type: 5, kids: [], id: 0, left: -1, right: -1, child: -1, red: false, start: END, size: 0 };
  for (const f of files) {
    const parts = f.path.split('/').filter(Boolean);
    let cur = root;
    parts.forEach((p, i) => {
      let n = cur.kids.find((k) => k.name === p);
      if (!n) { n = { name: p, type: i === parts.length - 1 ? 2 : 1, kids: [], id: -1, left: -1, right: -1, child: -1, red: false, start: END, size: 0 }; cur.kids.push(n); }
      if (i === parts.length - 1) n.data = f.data;
      cur = n;
    });
  }
  // đánh số mục, dựng cây đỏ-đen cân bằng cho con của từng kho
  const all: Node[] = [root];
  const build = (n: Node) => {
    const kids = [...n.kids].sort((a, b) => cmpName(a.name, b.name));
    kids.forEach((k) => { k.id = all.length; all.push(k); });
    const full = Math.floor(Math.log2(kids.length + 1)); // số tầng đầy đủ: nút ở tầng sâu hơn tô đỏ
    const mk = (lo: number, hi: number, depth: number): number => {
      if (lo > hi) return -1;
      const mid = (lo + hi + 1) >> 1, k = kids[mid];
      k.red = depth >= full; k.left = mk(lo, mid - 1, depth + 1); k.right = mk(mid + 1, hi, depth + 1);
      return k.id;
    };
    n.child = mk(0, kids.length - 1, 0);
    kids.forEach((k) => { if (k.type === 1) build(k); });
  };
  build(root);

  // luồng mini
  const streams = all.filter((n) => n.type === 2);
  const small = streams.filter((n) => (n.data?.length ?? 0) < CUTOFF && (n.data?.length ?? 0) > 0);
  const big = streams.filter((n) => (n.data?.length ?? 0) >= CUTOFF);
  const miniFat: number[] = [];
  const miniParts: Uint8Array[] = [];
  for (const n of small) {
    const len = n.data!.length, cnt = Math.ceil(len / MSS);
    n.start = miniFat.length; n.size = len;
    for (let i = 0; i < cnt; i++) miniFat.push(i === cnt - 1 ? END : miniFat.length + 1);
    const pad = new Uint8Array(cnt * MSS); pad.set(n.data!); miniParts.push(pad);
  }
  streams.filter((n) => !n.data?.length).forEach((n) => { n.start = END; n.size = 0; });
  const miniLen = miniFat.length * MSS;
  const secs = (bytes: number) => Math.ceil(bytes / SS);
  const nMiniFat = secs(miniFat.length * 4), nDir = secs(all.length * 128), nMini = secs(miniLen);
  const nBig = big.reduce((s, n) => s + secs(n.data!.length), 0);
  // số sector FAT/DIFAT phụ thuộc chính nó → lặp tới khi ổn định
  let nFat = 1, nDifat = 0;
  for (;;) {
    const total = nFat + nDifat + nMiniFat + nDir + nMini + nBig;
    const f = Math.ceil(total / (SS / 4)), d = f > 109 ? Math.ceil((f - 109) / (SS / 4 - 1)) : 0;
    if (f === nFat && d === nDifat) break;
    nFat = f; nDifat = d;
  }
  const total = nFat + nDifat + nMiniFat + nDir + nMini + nBig;
  const fat = new Uint32Array(nFat * (SS / 4)).fill(FREE);
  let s = 0;
  const fatSecs: number[] = []; for (let i = 0; i < nFat; i++) { fatSecs.push(s); fat[s++] = FATSECT; }
  const difSecs: number[] = []; for (let i = 0; i < nDifat; i++) { difSecs.push(s); fat[s++] = DIFSECT; }
  const chain = (cnt: number) => { if (!cnt) return END; const st = s; for (let i = 0; i < cnt; i++, s++) fat[s] = i === cnt - 1 ? END : s + 1; return st; };
  const miniFatStart = chain(nMiniFat), dirStart = chain(nDir), miniStart = chain(nMini);
  for (const n of big) { n.size = n.data!.length; n.start = chain(secs(n.size)); }
  root.start = nMini ? miniStart : END; root.size = miniLen;

  const out = new Uint8Array((total + 1) * SS);
  const dv = new DataView(out.buffer);
  const off = (sec: number) => (sec + 1) * SS;
  // đầu tệp
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  dv.setUint16(0x18, 0x3e, true); dv.setUint16(0x1a, 3, true); dv.setUint16(0x1c, 0xfffe, true);
  dv.setUint16(0x1e, 9, true); dv.setUint16(0x20, 6, true);
  dv.setUint32(0x2c, nFat, true); dv.setUint32(0x30, dirStart, true); dv.setUint32(0x38, CUTOFF, true);
  dv.setUint32(0x3c, nMiniFat ? miniFatStart : END, true); dv.setUint32(0x40, nMiniFat, true);
  dv.setUint32(0x44, nDifat ? difSecs[0] : END, true); dv.setUint32(0x48, nDifat, true);
  for (let i = 0; i < 109; i++) dv.setUint32(0x4c + i * 4, i < fatSecs.length ? fatSecs[i] : FREE, true);
  // DIFAT
  for (let d = 0; d < nDifat; d++) {
    const o = off(difSecs[d]);
    for (let i = 0; i < SS / 4 - 1; i++) { const k = 109 + d * (SS / 4 - 1) + i; dv.setUint32(o + i * 4, k < fatSecs.length ? fatSecs[k] : FREE, true); }
    dv.setUint32(o + SS - 4, d + 1 < nDifat ? difSecs[d + 1] : END, true);
  }
  // FAT
  fatSecs.forEach((sec, k) => { const o = off(sec); for (let i = 0; i < SS / 4; i++) dv.setUint32(o + i * 4, fat[k * (SS / 4) + i], true); });
  // MiniFAT
  if (nMiniFat) { const o = off(miniFatStart); for (let i = 0; i < nMiniFat * (SS / 4); i++) dv.setUint32(o + i * 4, i < miniFat.length ? miniFat[i] : FREE, true); }
  // thư mục
  const dO = off(dirStart);
  for (let i = 0; i < nDir * (SS / 128); i++) {
    const o = dO + i * 128, n = all[i];
    if (!n) { dv.setUint32(o + 68, NOSTREAM, true); dv.setUint32(o + 72, NOSTREAM, true); dv.setUint32(o + 76, NOSTREAM, true); continue; }
    const nm = n.name.slice(0, 31);
    for (let k = 0; k < nm.length; k++) dv.setUint16(o + k * 2, nm.charCodeAt(k), true);
    dv.setUint16(o + 64, (nm.length + 1) * 2, true);
    out[o + 66] = n.type; out[o + 67] = n.red ? 0 : 1;
    dv.setUint32(o + 68, n.left < 0 ? NOSTREAM : n.left, true); dv.setUint32(o + 72, n.right < 0 ? NOSTREAM : n.right, true); dv.setUint32(o + 76, n.child < 0 ? NOSTREAM : n.child, true);
    if (n.type !== 1) { dv.setUint32(o + 116, n.start, true); dv.setUint32(o + 120, n.size, true); }
  }
  // luồng mini rồi các luồng lớn (sector liên tiếp)
  let p = off(miniStart); for (const m of miniParts) { out.set(m, p); p += m.length; }
  for (const n of big) out.set(n.data!, off(n.start));
  return out;
}
