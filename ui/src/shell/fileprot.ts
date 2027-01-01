/* Bảo vệ tệp như Office (Mục 7.11): mật khẩu mở (mã hóa cả tệp), mật khẩu sửa (chỉ ghi giá trị băm vào tệp),
   khuyên mở chỉ đọc. Phần lõi không giao diện: đọc/ghi các phần XML và kiểm tra mật khẩu. */
import { progZip } from './save-progress';
import JSZip from 'jszip';
import { iterHash, utf16le, b64, unb64, randomBytes } from './crypto/hash';
import { encryptOoxml } from '../apps/ooxml/office-crypto';
import { legacyHash } from '../apps/sheet/protect';
import { noDirs } from './zip-clean';

export type ProtKind = 'writer' | 'sheet' | 'slide';
/** giá trị băm của mật khẩu sửa (giữ nguyên từ tệp gốc hoặc tạo mới khi đặt) */
export interface ModifyHash { alg: string; value: string; salt: string; spin: number; legacy?: string; word2010?: boolean }
export interface FileProt {
  /** mật khẩu mở (giữ trong bộ nhớ để mã hóa lại khi lưu, như Office) */
  open: string | null;
  modify: ModifyHash | null;
  readOnlyRec: boolean;
  /** người đặt mật khẩu sửa (Excel: userName của fileSharing) */
  user?: string;
}
export const NO_PROT: FileProt = { open: null, modify: null, readOnlyRec: false };

/* ---------- băm mật khẩu sửa ---------- */
const INIT = [0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9, 0x280c, 0xa96a, 0x4ec3];
const MATRIX = [
  [0xaefc, 0x4dd9, 0x9bb2, 0x2745, 0x4e8a, 0x9d14, 0x2a09], [0x7b61, 0xf6c2, 0xfda5, 0xeb6b, 0xc6f7, 0x9dcf, 0x2bbf], [0x4563, 0x8ac6, 0x05ad, 0x0b5a, 0x16b4, 0x2d68, 0x5ad0],
  [0x0375, 0x06ea, 0x0dd4, 0x1ba8, 0x3750, 0x6ea0, 0xdd40], [0xd849, 0xa0b3, 0x5147, 0xa28e, 0x553d, 0xaa7a, 0x44d5], [0x6f45, 0xde8a, 0xad35, 0x4a4b, 0x9496, 0x390d, 0x721a],
  [0xeb23, 0xc667, 0x9cef, 0x29ff, 0x53fe, 0xa7fc, 0x5fd9], [0x47d3, 0x8fa6, 0x0f6d, 0x1eda, 0x3db4, 0x7b68, 0xf6d0], [0xb861, 0x60e3, 0xc1c6, 0x93ad, 0x377b, 0x6ef6, 0xddec],
  [0x45a0, 0x8b40, 0x06a1, 0x0d42, 0x1a84, 0x3508, 0x6a10], [0xaa51, 0x4483, 0x8906, 0x022d, 0x045a, 0x08b4, 0x1168], [0x76b4, 0xed68, 0xcaf1, 0x85c3, 0x1ba7, 0x374e, 0x6e9c],
  [0x3730, 0x6e60, 0xdcc0, 0xa9a1, 0x4363, 0x86c6, 0x1dad], [0x3331, 0x6662, 0xccc4, 0x89a9, 0x0373, 0x06e6, 0x0dcc], [0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48c4],
];
/** Word: mật khẩu → khóa 32 bit kiểu Word 97 → chuỗi hex 8 ký tự đảo byte, rồi mới băm SHA (MS-OI29500 2.1.1729) */
export function wordLegacyKey(pw: string): string {
  const p = pw.slice(0, 15);
  if (!p) return '00000000';
  const bytes = Array.from(p, (ch) => { const c = ch.charCodeAt(0); return (c & 255) || (c >> 8); });
  let high = INIT[bytes.length - 1], line = 15 - bytes.length;
  for (const b0 of bytes) { let b = b0; for (const x of MATRIX[line++]) { if (b & 1) high ^= x; b >>= 1; } }
  const low = parseInt(legacyHash(p), 16);
  const v = ((high & 0xffff) << 16 | (low & 0xffff)) >>> 0;
  return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, v >>> 24].map((x) => x.toString(16).toUpperCase().padStart(2, '0')).join('');
}
const algOf = (sid: number) => ({ 1: 'MD2', 2: 'MD4', 3: 'MD5', 4: 'SHA-1', 12: 'SHA-256', 13: 'SHA-384', 14: 'SHA-512' } as Record<number, string>)[sid] ?? 'SHA-1';
/** băm mật khẩu sửa: H0 = H(muối + mật khẩu), Hn = H(Hn-1 + số lặp).
    Mật khẩu sửa của Word (w:writeProtection) băm thẳng mật khẩu như Excel – đối chiếu tệp Word thật (mẫu Apache POI bug53475);
    khóa kiểu Word 97 chỉ dùng cho Hạn chế chỉnh sửa (documentProtection) – vẫn thử khi kiểm tra cho chắc. */
function modHash(pw: string, alg: string, salt: Uint8Array, spin: number) {
  return b64(iterHash(alg, salt, utf16le(pw), spin, false));
}
export function makeModify(kind: ProtKind, pw: string): ModifyHash {
  const salt = randomBytes(16), spin = 100000;
  return { alg: 'SHA-512', value: modHash(pw, 'SHA-512', salt, spin), salt: b64(salt), spin, word2010: kind === 'writer' };
}
/** kiểm tra mật khẩu sửa; thuật toán chưa hỗ trợ → coi như đúng (không chặn người dùng) */
export function checkModify(kind: ProtKind, m: ModifyHash, pw: string): boolean {
  if (m.legacy) return legacyHash(pw) === m.legacy.toUpperCase();
  try {
    if (modHash(pw, m.alg, unb64(m.salt), m.spin) === m.value) return true;
    return kind === 'writer' && modHash(wordLegacyKey(pw), m.alg, unb64(m.salt), m.spin) === m.value;
  } catch { return true; }
}

/* ---------- đọc / ghi phần XML ---------- */
const PART: Record<ProtKind, string> = { writer: 'word/settings.xml', sheet: 'xl/workbook.xml', slide: 'ppt/presentation.xml' };
const TAG: Record<ProtKind, RegExp> = {
  writer: /<w:writeProtection\b[^>]*?(?:\/>|>\s*<\/w:writeProtection>)/,
  sheet: /<(?:\w+:)?fileSharing\b[^>]*?(?:\/>|>\s*<\/(?:\w+:)?fileSharing>)/,
  slide: /<p:modifyVerifier\b[^>]*?(?:\/>|>\s*<\/p:modifyVerifier>)/,
};
const attrs = (tag: string) => { const m = new Map<string, string>(); for (const x of tag.matchAll(/([\w:]+)="([^"]*)"/g)) m.set(x[1].replace(/^\w+:/, ''), x[2]); return m; };
const on = (v?: string) => v === '1' || v === 'true' || v === 'on';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');

/** đọc mật khẩu sửa / khuyên chỉ đọc từ gói OOXML (đã giải mã) */
export async function readProt(zip: ArrayBuffer | Uint8Array, kind: ProtKind): Promise<Omit<FileProt, 'open'>> {
  try {
    const z = await JSZip.loadAsync(zip);
    const xml = await z.file(PART[kind])?.async('string');
    const tag = xml?.match(TAG[kind])?.[0];
    if (!tag) return { modify: null, readOnlyRec: false };
    const a = attrs(tag);
    let modify: ModifyHash | null = null;
    if (a.get('hashValue') && a.get('saltValue')) modify = { alg: a.get('algorithmName') ?? 'SHA-512', value: a.get('hashValue')!, salt: a.get('saltValue')!, spin: +(a.get('spinCount') ?? 100000) };
    else if (a.get('hash') && a.get('salt')) modify = { alg: algOf(+(a.get('cryptAlgorithmSid') ?? 4)), value: a.get('hash')!, salt: a.get('salt')!, spin: +(a.get('cryptSpinCount') ?? 100000), word2010: true };
    else if (a.get('hashData') && a.get('saltData')) modify = { alg: algOf(+(a.get('cryptAlgorithmSid') ?? 4)), value: a.get('hashData')!, salt: a.get('saltData')!, spin: +(a.get('spinCount') ?? 100000) };
    else if (a.get('reservationPassword')) modify = { alg: '', value: '', salt: '', spin: 0, legacy: a.get('reservationPassword')! };
    return { modify, readOnlyRec: on(a.get(kind === 'writer' ? 'recommended' : 'readOnlyRecommended')), user: a.get('userName') };
  } catch { return { modify: null, readOnlyRec: false }; }
}

function protTag(kind: ProtKind, p: FileProt): string {
  const m = p.modify;
  if (!m && !p.readOnlyRec) return '';
  if (kind === 'writer') {
    const h = !m ? '' : m.word2010 && !m.legacy
      ? ` w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="${{ 'SHA-1': 4, 'SHA-256': 12, 'SHA-384': 13, 'SHA-512': 14, MD5: 3 }[m.alg] ?? 14}" w:cryptSpinCount="${m.spin}" w:hash="${m.value}" w:salt="${m.salt}"`
      : ` w:algorithmName="${m.alg}" w:hashValue="${m.value}" w:saltValue="${m.salt}" w:spinCount="${m.spin}"`;
    return `<w:writeProtection${p.readOnlyRec ? ' w:recommended="1"' : ''}${h}/>`;
  }
  if (kind === 'sheet') {
    const h = !m ? '' : m.legacy ? ` reservationPassword="${m.legacy}"` : ` algorithmName="${m.alg}" hashValue="${m.value}" saltValue="${m.salt}" spinCount="${m.spin}"`;
    return `<fileSharing${p.readOnlyRec ? ' readOnlyRecommended="1"' : ''}${p.user ? ` userName="${esc(p.user)}"` : ''}${h}/>`;
  }
  if (!m || m.legacy) return '';
  return `<p:modifyVerifier algorithmName="${m.alg}" hashValue="${m.value}" saltValue="${m.salt}" spinCount="${m.spin}"/>`;
}

/** ghi mật khẩu sửa / khuyên chỉ đọc vào gói rồi mã hóa nếu có mật khẩu mở */
export async function sealFile(zip: Uint8Array, kind: ProtKind, p: FileProt): Promise<Uint8Array> {
  let out = zip;
  const z = await JSZip.loadAsync(zip);
  const f = z.file(PART[kind]);
  if (f) {
    const xml = await f.async('string');
    const tag = protTag(kind, p);
    let nx = xml.replace(TAG[kind], '');
    if (tag) {
      if (kind === 'writer') nx = nx.replace(/(<w:settings\b[^>]*>)/, `$1${tag}`);
      else if (kind === 'sheet') {
        const fv = nx.match(/<(?:\w+:)?fileVersion\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?fileVersion>)/);
        nx = fv ? nx.replace(fv[0], fv[0] + tag) : nx.replace(/(<(?:\w+:)?workbook\b[^>]*>)/, `$1${tag}`);
      } else {
        // p:modifyVerifier đứng sau defaultTextStyle, trước extLst cuối của p:presentation
        const ext = nx.lastIndexOf('<p:extLst'), after = Math.max(nx.lastIndexOf('</p:defaultTextStyle>'), nx.lastIndexOf('<p:notesSz'), nx.lastIndexOf('</p:sldIdLst>'));
        const at = ext > after ? ext : nx.lastIndexOf('</p:presentation>');
        if (at > 0) nx = nx.slice(0, at) + tag + nx.slice(at);
      }
    }
    if (nx !== xml) { z.file(PART[kind], nx); out = await noDirs(z).generateAsync({ type: 'uint8array', compression: 'DEFLATE' }, progZip()); }
  }
  return p.open ? encryptOoxml(out, p.open) : out;
}
