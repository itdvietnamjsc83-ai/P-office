/* Giải mã tệp Office 97–2003 có mật khẩu mở (MS-OFFCRYPTO 2.3.6, MS-DOC 2.2.6, MS-XLS 2.2.10, MS-PPT 2.3.7):
   RC4 (Office 97/2000) và RC4 CryptoAPI (Office XP/2003). Kết quả là tệp ghép đã giải mã, đọc tiếp bằng bộ đọc .doc/.xls/.ppt sẵn có. */
import { readCfb, type Cfb } from './cfb';
import { writeCfb } from './cfb-write';
import { rc4 } from '../../shell/crypto/cipher';
import { md5, sha1, concat, utf16le, u32le, eqBytes } from '../../shell/crypto/hash';
import { WrongPassword, UnsupportedCrypto } from './office-crypto';

export type LegacyKind = 'doc' | 'xls' | 'ppt';

/** Bộ khóa RC4 theo khối: key(block) */
interface RC4Key { key: (block: number) => Uint8Array }

/** đọc phần mô tả mã hóa (EncryptionVersionInfo + header/verifier) và kiểm tra mật khẩu */
function keyFromInfo(info: Uint8Array, password: string): RC4Key {
  const dv = new DataView(info.buffer, info.byteOffset, info.byteLength);
  const major = dv.getUint16(0, true), minor = dv.getUint16(2, true);
  if (major === 1 && minor === 1) {
    // RC4 kiểu Office 97/2000 (MD5)
    const salt = info.subarray(4, 20), ev = info.subarray(20, 36), evh = info.subarray(36, 52);
    const h0 = md5(utf16le(password)).subarray(0, 5);
    const buf = new Uint8Array(21 * 16); for (let i = 0; i < 16; i++) { buf.set(h0, i * 21); buf.set(salt, i * 21 + 5); }
    const h1 = md5(buf).subarray(0, 5);
    const key = (block: number) => md5(concat(h1, u32le(block))).subarray(0, 16);
    const r = rc4(key(0)); const v = r(ev), vh = r(evh);
    if (!eqBytes(md5(v), vh)) throw new WrongPassword();
    return { key };
  }
  if ((major === 2 || major === 3 || major === 4) && minor === 2) {
    // RC4 CryptoAPI (SHA-1)
    const hdrSize = dv.getUint32(8, true), h = 12;
    const algId = dv.getUint32(h + 8, true);
    if (algId && algId !== 0x6801) throw new UnsupportedCrypto('Kiểu mã hóa của tệp này chưa được hỗ trợ.');
    const keyBits = dv.getUint32(h + 16, true) || 40;
    let o = h + hdrSize;
    const saltSize = dv.getUint32(o, true); o += 4;
    const salt = info.subarray(o, o + saltSize); o += saltSize;
    const ev = info.subarray(o, o + 16); o += 16;
    const hs = dv.getUint32(o, true); o += 4;
    const evh = info.subarray(o, o + hs);
    const h0 = sha1(concat(salt, utf16le(password)));
    const key = (block: number) => {
      const hf = sha1(concat(h0, u32le(block)));
      if (keyBits === 40) { const k = new Uint8Array(16); k.set(hf.subarray(0, 5)); return k; }
      return hf.subarray(0, keyBits / 8);
    };
    const r = rc4(key(0)); const v = r(ev), vh = r(evh);
    if (!eqBytes(sha1(v), vh.subarray(0, 20))) throw new WrongPassword();
    return { key };
  }
  throw new UnsupportedCrypto('Kiểu mã hóa của tệp này chưa được hỗ trợ.');
}

/** giải mã cả luồng theo khối (mỗi khối một khóa mới), vị trí khóa = vị trí byte trong luồng */
function streamXor(k: RC4Key, data: Uint8Array, blockSize: number, from = 0, to = data.length, keep?: (pos: number) => boolean): Uint8Array {
  const out = data.slice();
  for (let b = Math.floor(from / blockSize); b * blockSize < to; b++) {
    const s = b * blockSize, e = Math.min(s + blockSize, data.length);
    const ks = rc4(k.key(b))(new Uint8Array(e - s));
    for (let i = Math.max(s, from); i < Math.min(e, to); i++) if (!keep?.(i)) out[i] = data[i] ^ ks[i - s];
  }
  return out;
}

const u16 = (b: Uint8Array, o: number) => b[o] | (b[o + 1] << 8);
const u32 = (b: Uint8Array, o: number) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
const xlsStream = (c: Cfb) => (c.read('Workbook') ? 'Workbook' : c.read('Book') ? 'Book' : null);

/** tệp 97–2003 này có mật khẩu mở không (trả về loại tệp) */
export function legacyEncrypted(c: Cfb): LegacyKind | null {
  const wd = c.read('WordDocument');
  if (wd && wd.length > 0x44 && u16(wd, 0) === 0xa5ec) return u16(wd, 10) & 0x0100 ? 'doc' : null;
  const wbName = xlsStream(c);
  if (wbName) {
    const wb = c.read(wbName)!;
    // FILEPASS đứng sau BOF ở phần chung của sổ
    for (let o = 0, n = 0; o + 4 <= wb.length && n < 64; n++) {
      const t = u16(wb, o), len = u16(wb, o + 2);
      if (t === 0x002f) return 'xls';
      if (t === 0x0085 || t === 0x000a) break; // BoundSheet hoặc EOF: không có FILEPASS
      o += 4 + len;
    }
    return null;
  }
  const cu = c.read('Current User');
  if (cu && cu.length >= 20 && c.read('PowerPoint Document')) return u32(cu, 12) === 0xf3d1c4df ? 'ppt' : null;
  return null;
}

function rebuild(c: Cfb, repl: Record<string, Uint8Array>): Uint8Array {
  return writeCfb(c.streams().map((s) => ({ path: s.path, data: repl[s.path] ?? s.data })));
}

function decryptDoc(c: Cfb, password: string): Uint8Array {
  const wd = c.read('WordDocument')!;
  const flags = u16(wd, 10);
  if (flags & 0x8000) throw new UnsupportedCrypto('Tệp .doc dùng kiểu che giấu XOR của Word 95, chưa được hỗ trợ.');
  const tName = flags & 0x0200 ? '1Table' : '0Table';
  const tbl = c.read(tName);
  if (!tbl) throw new Error('Tệp .doc thiếu luồng bảng (Table).');
  const k = keyFromInfo(tbl, password);
  const wdOut = streamXor(k, wd, 512, 0x44);
  // bỏ cờ mã hóa/che giấu, lKey = 0
  const f2 = flags & ~0x8100; wdOut[10] = f2 & 255; wdOut[11] = f2 >> 8;
  wdOut.fill(0, 0x0e, 0x12);
  const repl: Record<string, Uint8Array> = { WordDocument: wdOut, [tName]: streamXor(k, tbl, 512) };
  const data = c.read('Data'); if (data) repl.Data = streamXor(k, data, 512);
  return rebuild(c, repl);
}

const XLS_PLAIN = new Set([0x0809, 0x002f, 0x0194, 0x0195, 0x00e1, 0x0196, 0x0138]);
function decryptXls(c: Cfb, password: string): Uint8Array {
  const name = xlsStream(c)!;
  const wb = c.read(name)!;
  let fp = -1;
  for (let o = 0; o + 4 <= wb.length; o += 4 + u16(wb, o + 2)) if (u16(wb, o) === 0x002f) { fp = o; break; }
  if (fp < 0) throw new Error('Không tìm thấy phần mã hóa của sổ .xls.');
  const fpLen = u16(wb, fp + 2), fpData = wb.subarray(fp + 4, fp + 4 + fpLen);
  if (u16(fpData, 0) === 0) throw new UnsupportedCrypto('Sổ .xls dùng kiểu che giấu XOR của Excel 95, chưa được hỗ trợ.');
  const k = keyFromInfo(fpData.subarray(2), password);
  // đánh dấu các byte giữ nguyên: đầu bản ghi, các bản ghi không mã hóa, lbPlyPos của BoundSheet8
  const plain = new Uint8Array(wb.length);
  for (let o = 0; o + 4 <= wb.length;) {
    const t = u16(wb, o), len = u16(wb, o + 2);
    plain.fill(1, o, o + 4);
    if (XLS_PLAIN.has(t)) plain.fill(1, o + 4, o + 4 + len);
    else if (t === 0x0085) plain.fill(1, o + 4, o + 8);
    o += 4 + len;
  }
  const out = streamXor(k, wb, 1024, 0, wb.length, (i) => plain[i] === 1);
  // FILEPASS → bản ghi trống cùng độ dài (giữ nguyên vị trí các trang tính)
  out.fill(0, fp, fp + 2); out.fill(0, fp + 4, fp + 4 + fpLen);
  return rebuild(c, { [name]: out });
}

function decryptPpt(c: Cfb, password: string): Uint8Array {
  const doc = c.read('PowerPoint Document')!.slice(), cu = c.read('Current User')!.slice();
  const offEdit = u32(cu, 16);
  // thư mục lưu trữ: các UserEditAtom từ mới tới cũ (không mã hóa)
  const persist = new Map<number, number>();
  let encRef = 0, e = offEdit;
  for (let guard = 0; e > 0 && e + 8 <= doc.length && guard < 1000; guard++) {
    if (u16(doc, e + 2) !== 0x0ff5) break;
    const len = u32(doc, e + 4), d = e + 8;
    if (!encRef && len >= 32) encRef = u32(doc, d + 28);
    const pd = u32(doc, d + 12);
    if (u16(doc, pd + 2) === 0x1772) {
      const end = pd + 8 + u32(doc, pd + 4);
      for (let o = pd + 8; o + 4 <= end;) { const h = u32(doc, o); o += 4; const id0 = h & 0xfffff, n = h >>> 20; for (let i = 0; i < n && o + 4 <= end; i++, o += 4) if (!persist.has(id0 + i)) persist.set(id0 + i, u32(doc, o)); }
    }
    const last = u32(doc, d + 8); if (!last || last === e) break; e = last;
  }
  const encOff = persist.get(encRef);
  if (encOff === undefined || u16(doc, encOff + 2) !== 0x2f14) throw new Error('Không tìm thấy phần mã hóa của bản trình bày.');
  // CryptSession10Container → DocumentEncryptionAtom (0x2F15)
  const cs = doc.subarray(encOff + 8, encOff + 8 + u32(doc, encOff + 4));
  const info = u16(cs, 2) === 0x2f15 ? cs.subarray(8, 8 + u32(cs, 4)) : cs;
  const k = keyFromInfo(info, password);
  for (const [id, off] of persist) {
    if (id === encRef || off + 8 > doc.length) continue;
    const r = rc4(k.key(id));
    const hdr = r(doc.subarray(off, off + 8));
    const len = u32(hdr, 4);
    if (off + 8 + len > doc.length) continue;
    doc.set(hdr, off); doc.set(r(doc.subarray(off + 8, off + 8 + len)), off + 8);
  }
  // CurrentUserAtom: headerToken về giá trị "không mã hóa"
  cu.set(u32le(0xe391c05f), 12);
  const repl: Record<string, Uint8Array> = { 'PowerPoint Document': doc, 'Current User': cu };
  const pics = c.read('Pictures'); if (pics) repl.Pictures = decryptPptPictures(k, pics.slice());
  return rebuild(c, repl);
}

/** ảnh trong luồng Pictures: mỗi phần (đầu bản ghi, mã định danh, thẻ, dữ liệu ảnh) giải mã bằng khóa khối 0 mới */
function decryptPptPictures(k: RC4Key, p: Uint8Array): Uint8Array {
  const part = (o: number, n: number) => { if (n > 0 && o + n <= p.length) p.set(rc4(k.key(0))(p.subarray(o, o + n)), o); };
  for (let o = 0; o + 8 <= p.length;) {
    part(o, 8);
    let inst = u16(p, o) >> 4, type = u16(p, o + 2);
    const len = u32(p, o + 4), end = o + 8 + len;
    if (end > p.length || len === 0) break;
    let q = o + 8;
    try {
      if (type === 0xf007) {
        for (const n of [1, 1, 16, 2, 4, 4, 4, 1, 1, 1, 1]) { part(q, n); q += n; }
        const cbName = p[q - 3]; if (cbName) { part(q, cbName); q += cbName; }
        if (q >= end) { o = end; continue; }
        part(q, 8); inst = u16(p, q) >> 4; type = u16(p, q + 2); q += 8;
      }
      const two = [0x217, 0x3d5, 0x46b, 0x543, 0x6e1, 0x6e3, 0x6e5, 0x7a9].includes(inst) ? 2 : 1;
      for (let i = 0; i < two; i++) { part(q, 16); q += 16; }
      const nx = type === 0xf01a || type === 0xf01b || type === 0xf01c ? 34 : 1;
      part(q, nx); q += nx;
      part(q, end - q);
    } catch { /* ảnh hỏng: bỏ qua */ }
    o = end;
  }
  return p;
}

/** Giải mã tệp 97–2003 có mật khẩu → tệp ghép không mật khẩu. Sai mật khẩu → WrongPassword. */
export function decryptLegacy(buf: ArrayBuffer | Uint8Array, password: string): ArrayBuffer {
  const c = readCfb(buf);
  const kind = legacyEncrypted(c);
  if (!kind) return (buf instanceof Uint8Array ? buf.slice() : buf.slice(0)) as ArrayBuffer;
  const out = kind === 'doc' ? decryptDoc(c, password) : kind === 'xls' ? decryptXls(c, password) : decryptPpt(c, password);
  return out.slice().buffer;
}
