/* Bảo vệ trang tính như Excel (S20 góp ý sau 1.0.2): hộp thoại Bảo vệ trang tính (mật khẩu + các thao tác cho phép),
   Khóa ô (Style.unlocked), kiểm tra thao tác khi trang được bảo vệ, đọc/ghi <sheetProtection> của XLSX.
   Mật khẩu ghi theo cách của Excel 2013+: SHA-512, muối 16 byte, lặp 100.000 lần (hash rồi tới số lặp 4 byte little-endian);
   đọc được cả mật khẩu kiểu cũ (password="XXXX", băm 16 bit). */
import type { Cell, EditRange, ProtKey, SheetData, SheetProt } from './model';
export type { EditRange, ProtKey, SheetProt };

/** Thao tác cho phép khi trang được bảo vệ – khóa là tên thuộc tính trong <sheetProtection>;
 *  def: giá trị mặc định của thuộc tính trong XLSX (true = bị khóa, không cho làm) */
export const PROT_ACTIONS: { k: ProtKey; label: string; def: boolean }[] = [
  { k: 'selectLockedCells', label: 'Chọn ô đã khóa', def: false },
  { k: 'selectUnlockedCells', label: 'Chọn ô không khóa', def: false },
  { k: 'formatCells', label: 'Định dạng ô', def: true },
  { k: 'formatColumns', label: 'Định dạng cột', def: true },
  { k: 'formatRows', label: 'Định dạng hàng', def: true },
  { k: 'insertColumns', label: 'Chèn cột', def: true },
  { k: 'insertRows', label: 'Chèn hàng', def: true },
  { k: 'insertHyperlinks', label: 'Chèn liên kết', def: true },
  { k: 'deleteColumns', label: 'Xóa cột', def: true },
  { k: 'deleteRows', label: 'Xóa hàng', def: true },
  { k: 'sort', label: 'Sắp xếp', def: true },
  { k: 'autoFilter', label: 'Dùng Lọc tự động', def: true },
  { k: 'pivotTables', label: 'Dùng PivotTable và PivotChart', def: true },
  { k: 'objects', label: 'Sửa đối tượng', def: false },
  { k: 'scenarios', label: 'Sửa kịch bản', def: false },
];
/** mặc định của Excel: chỉ cho chọn ô (đã khóa và không khóa) */
export const DEFAULT_ALLOW: ProtKey[] = ['selectLockedCells', 'selectUnlockedCells'];

export const protOf = (sd: SheetData): SheetProt | null => (sd.protected ? sd.prot ?? { allow: DEFAULT_ALLOW } : null);
/** trang đang bảo vệ có cho phép thao tác này không (trang không bảo vệ: luôn cho) */
export const allows = (sd: SheetData, k: ProtKey) => { const p = protOf(sd); return !p || p.allow.includes(k); };
export const isLocked = (c?: Cell) => !c?.s?.unlocked;
/** Vùng cho phép sửa phủ ô (r, c): 'free' = sửa được ngay (vùng không mật khẩu hoặc đã mở khóa),
 *  EditRange = vùng có mật khẩu chưa mở khóa, null = không thuộc vùng nào */
export function inEditRange(sd: SheetData, r: number, c: number, unlocked?: (title: string) => boolean): 'free' | EditRange | null {
  let need: EditRange | null = null;
  for (const er of sd.editRanges ?? []) {
    if (!er.refs.some((x) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1)) continue;
    if (!er.hash && !er.pw) return 'free';
    if (unlocked?.(er.title)) return 'free';
    need ??= er;
  }
  return need;
}
export const WB_PROT_MSG = 'Sổ làm việc đang được bảo vệ cấu trúc nên không thể thêm, xóa, đổi tên, di chuyển, ẩn/hiện trang tính hay đổi màu tab. Bỏ bảo vệ ở Xem lại › Bảo vệ sổ làm việc.';
export const PROT_MSG = 'Ô hoặc biểu đồ bạn đang cố thay đổi nằm trên trang tính được bảo vệ. Để thay đổi, hãy bỏ bảo vệ trang tính (Xem lại › Bỏ bảo vệ trang tính); có thể cần mật khẩu.';

/* ---------- đọc / ghi XLSX ---------- */
/** đọc thuộc tính <sheetProtection> (attr(name) → giá trị chuỗi hoặc null) */
export function readProt(attr: (n: string) => string | null): SheetProt {
  const on = (n: string, def: boolean) => { const v = attr(n); return v === null ? def : v === '1' || v === 'true'; };
  const p: SheetProt = { allow: PROT_ACTIONS.filter((a) => !on(a.k, a.def)).map((a) => a.k) };
  const pw = attr('password'); if (pw) p.pw = pw;
  const alg = attr('algorithmName'), value = attr('hashValue'), salt = attr('saltValue'), spin = attr('spinCount');
  if (alg && value && salt) p.hash = { alg, value, salt, spin: Number(spin ?? 100000) || 100000 };
  return p;
}
export function protXml(p: SheetProt | null | undefined): string {
  const q = p ?? { allow: DEFAULT_ALLOW };
  const a: string[] = [];
  if (q.hash) a.push(`algorithmName="${q.hash.alg}"`, `hashValue="${q.hash.value}"`, `saltValue="${q.hash.salt}"`, `spinCount="${q.hash.spin}"`);
  else if (q.pw) a.push(`password="${q.pw}"`);
  a.push('sheet="1"');
  PROT_ACTIONS.forEach(({ k, def }) => { const locked = !q.allow.includes(k); if (locked !== def) a.push(`${k}="${locked ? 1 : 0}"`); });
  return `<sheetProtection ${a.join(' ')}/>`;
}

/* ---------- mật khẩu ---------- */
const utf16le = (s: string) => { const b = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); b[i * 2] = c & 255; b[i * 2 + 1] = c >> 8; } return b; };
const b64 = (b: Uint8Array) => btoa(String.fromCharCode(...b));
const unb64 = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
/** băm mật khẩu kiểu Excel 2013+ (SHA-512 lặp spin lần) */
export function hashPassword(pw: string, salt?: Uint8Array, spin = 100000) {
  const sb = salt ?? crypto.getRandomValues(new Uint8Array(16));
  const first = new Uint8Array(sb.length + pw.length * 2); first.set(sb); first.set(utf16le(pw), sb.length);
  let h = sha512(first);
  const buf = new Uint8Array(68);
  for (let i = 0; i < spin; i++) { buf.set(h); buf[64] = i & 255; buf[65] = (i >>> 8) & 255; buf[66] = (i >>> 16) & 255; buf[67] = (i >>> 24) & 255; h = sha512(buf); }
  return { alg: 'SHA-512', value: b64(h), salt: b64(sb), spin };
}
/** băm 16 bit kiểu cũ (thuộc tính password) */
export function legacyHash(pw: string): string {
  const bytes = Array.from(pw, (ch) => { const c = ch.charCodeAt(0); return (c & 255) || (c >> 8); });
  let v = 0;
  const rot = (x: number) => ((x >> 14) & 1) | ((x << 1) & 0x7fff);
  for (let i = bytes.length - 1; i >= 0; i--) { v = rot(v); v ^= bytes[i]; }
  v = rot(v); v ^= bytes.length; v ^= 0xce4b;
  return (v & 0xffff).toString(16).toUpperCase().padStart(4, '0');
}
/** kiểm tra mật khẩu bỏ bảo vệ; trang không đặt mật khẩu → luôn đúng */
export function checkPassword(p: SheetProt, pw: string): boolean {
  if (p.hash) {
    if (p.hash.alg.replace('-', '').toUpperCase() !== 'SHA512') return true; // thuật toán khác: không kiểm được, cho qua như bản cũ
    return hashPassword(pw, unb64(p.hash.salt), p.hash.spin).value === p.hash.value;
  }
  if (p.pw) return legacyHash(pw) === p.pw.toUpperCase();
  return true;
}
export const hasPassword = (p: SheetProt | null) => !!p && (!!p.hash || !!p.pw);

/* ---------- SHA-512 thuần JS (cặp 32 bit cao/thấp); hằng số tính từ căn bậc 2, bậc 3 của các số nguyên tố ---------- */
const PRIMES: number[] = []; for (let n = 2; PRIMES.length < 80; n++) if (PRIMES.every((p) => n % p)) PRIMES.push(n);
function iroot(x: bigint, k: number): bigint {
  const K = BigInt(k);
  // điểm xuất phát chắc chắn lớn hơn nghiệm → Newton giảm dần, hội tụ sau vài bước
  let r = BigInt(Math.ceil(Number(x) ** (1 / k) * (1 + 1e-9))) + 1n;
  for (;;) {
    const nr = ((K - 1n) * r + x / r ** (K - 1n)) / K;
    if (nr >= r) { while (r ** K > x) r--; while ((r + 1n) ** K <= x) r++; return r; }
    r = nr;
  }
}
const M64 = (1n << 64n) - 1n;
const KH = new Int32Array(80), KL = new Int32Array(80), IH = new Int32Array(8), IL = new Int32Array(8);
let ready = false;
function init() {
  PRIMES.forEach((p, i) => { const v = iroot(BigInt(p) << 192n, 3) & M64; KH[i] = Number(v >> 32n) | 0; KL[i] = Number(v & 0xffffffffn) | 0; });
  PRIMES.slice(0, 8).forEach((p, i) => { const v = iroot(BigInt(p) << 128n, 2) & M64; IH[i] = Number(v >> 32n) | 0; IL[i] = Number(v & 0xffffffffn) | 0; });
  ready = true;
}
const WH = new Int32Array(80), WL = new Int32Array(80);
const C32 = 4294967296;
function block(hh: Int32Array, hl: Int32Array, m: Uint8Array, pos: number) {
  for (let i = 0; i < 16; i++) { const j = pos + i * 8; WH[i] = (m[j] << 24) | (m[j + 1] << 16) | (m[j + 2] << 8) | m[j + 3]; WL[i] = (m[j + 4] << 24) | (m[j + 5] << 16) | (m[j + 6] << 8) | m[j + 7]; }
  for (let i = 16; i < 80; i++) {
    let xh = WH[i - 15], xl = WL[i - 15];
    const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7);
    const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));
    xh = WH[i - 2]; xl = WL[i - 2];
    const s1h = ((xh >>> 19) | (xl << 13)) ^ ((xl >>> 29) | (xh << 3)) ^ (xh >>> 6);
    const s1l = ((xl >>> 19) | (xh << 13)) ^ ((xh >>> 29) | (xl << 3)) ^ ((xl >>> 6) | (xh << 26));
    const l = (s0l >>> 0) + (s1l >>> 0) + (WL[i - 7] >>> 0) + (WL[i - 16] >>> 0);
    WH[i] = (s0h + s1h + WH[i - 7] + WH[i - 16] + Math.floor(l / C32)) | 0; WL[i] = l | 0;
  }
  let ah = hh[0], al = hl[0], bh = hh[1], bl = hl[1], ch = hh[2], cl = hl[2], dh = hh[3], dl = hl[3];
  let eh = hh[4], el = hl[4], fh = hh[5], fl = hl[5], gh = hh[6], gl = hl[6], hh7 = hh[7], hl7 = hl[7];
  for (let i = 0; i < 80; i++) {
    const S1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
    const S1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
    const chh = (eh & fh) ^ (~eh & gh), chl = (el & fl) ^ (~el & gl);
    let l = (hl7 >>> 0) + (S1l >>> 0) + (chl >>> 0) + (KL[i] >>> 0) + (WL[i] >>> 0);
    const t1h = (hh7 + S1h + chh + KH[i] + WH[i] + Math.floor(l / C32)) | 0, t1l = l | 0;
    const S0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
    const S0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
    const mjh = (ah & bh) ^ (ah & ch) ^ (bh & ch), mjl = (al & bl) ^ (al & cl) ^ (bl & cl);
    l = (S0l >>> 0) + (mjl >>> 0);
    const t2h = (S0h + mjh + Math.floor(l / C32)) | 0, t2l = l | 0;
    hh7 = gh; hl7 = gl; gh = fh; gl = fl; fh = eh; fl = el;
    l = (dl >>> 0) + (t1l >>> 0); eh = (dh + t1h + Math.floor(l / C32)) | 0; el = l | 0;
    dh = ch; dl = cl; ch = bh; cl = bl; bh = ah; bl = al;
    l = (t1l >>> 0) + (t2l >>> 0); ah = (t1h + t2h + Math.floor(l / C32)) | 0; al = l | 0;
  }
  const out = [ah, al, bh, bl, ch, cl, dh, dl, eh, el, fh, fl, gh, gl, hh7, hl7];
  for (let k = 0; k < 8; k++) { const l = (hl[k] >>> 0) + (out[k * 2 + 1] >>> 0); hh[k] = (hh[k] + out[k * 2] + Math.floor(l / C32)) | 0; hl[k] = l | 0; }
}
export function sha512(msg: Uint8Array): Uint8Array {
  if (!ready) init();
  const n = msg.length, len = ((n + 17 + 127) >> 7) << 7;
  const m = new Uint8Array(len); m.set(msg); m[n] = 0x80;
  const bits = n * 8;
  m[len - 1] = bits & 255; m[len - 2] = (bits >>> 8) & 255; m[len - 3] = (bits >>> 16) & 255; m[len - 4] = (bits >>> 24) & 255; m[len - 5] = Math.floor(bits / C32) & 255;
  const hh = IH.slice(), hl = IL.slice();
  for (let p = 0; p < len; p += 128) block(hh, hl, m, p);
  const out = new Uint8Array(64);
  for (let i = 0; i < 8; i++) for (let k = 0; k < 4; k++) { out[i * 8 + k] = (hh[i] >>> (24 - 8 * k)) & 255; out[i * 8 + 4 + k] = (hl[i] >>> (24 - 8 * k)) & 255; }
  return out;
}

/* ---------- kiểm tra thao tác trên trang được bảo vệ ---------- */
/** thuộc tính trang không phải nội dung ô: thuộc tính nào cần quyền gì (không có trong bảng → không được sửa) */
const PROP_NEED: Record<string, ProtKey | 'ok'> = {
  setup: 'ok', freeze: 'ok', split: 'ok', view: 'ok', color: 'ok', fitRows: 'ok', fitCols: 'ok', full: 'ok', lockC: 'formatColumns', lockR: 'formatRows', name: 'ok', hidden: 'ok', veryHidden: 'ok', breaks: 'ok',
  colW: 'formatColumns', rowH: 'formatRows', filter: 'autoFilter', charts: 'objects', pics: 'objects', ink: 'objects',
};
/** sửa đổi prev → next của một trang đang bảo vệ có được phép không; null = được, chuỗi = lời báo */
export function protViolation(prev: SheetData, next: SheetData, cellKeys: string[] | null, canEdit?: (a: string) => boolean): string | null {
  if (prev === next) return null;
  const p = protOf(prev); if (!p) return null;
  const ok = (k: ProtKey) => p.allow.includes(k);
  const P = prev as unknown as Record<string, unknown>, N = next as unknown as Record<string, unknown>;
  for (const k of new Set([...Object.keys(P), ...Object.keys(N)])) {
    if (k === 'cells' || k === 'protected' || k === 'prot' || P[k] === N[k] || JSON.stringify(P[k]) === JSON.stringify(N[k])) continue;
    const need = PROP_NEED[k];
    if (need === 'ok') continue;
    if (!need || !ok(need)) return PROT_MSG;
  }
  if (prev.cells === next.cells) return null;
  const keys = cellKeys ?? [...new Set([...Object.keys(prev.cells), ...Object.keys(next.cells)])];
  for (const a of keys) {
    const o = prev.cells[a], n = next.cells[a];
    if (o === n) continue;
    const content = (o?.v ?? '') !== (n?.v ?? '') || (o?.note ?? '') !== (n?.note ?? '') || (o?.link ?? '') !== (n?.link ?? '');
    if (content && isLocked(o) && !canEdit?.(a)) return PROT_MSG;
    if ((o?.link ?? '') !== (n?.link ?? '') && !ok('insertHyperlinks')) return PROT_MSG;
    if (JSON.stringify(o?.s ?? {}) !== JSON.stringify(n?.s ?? {}) && !ok('formatCells')) return PROT_MSG;
  }
  return null;
}
