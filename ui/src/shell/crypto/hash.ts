/* Hàm băm thuần JS (đồng bộ) cho mật khẩu và mã hóa tệp Office: SHA-1, MD5, SHA-512, HMAC.
   Viết tay thay WebCrypto vì cần chạy đồng bộ hàng trăm nghìn vòng (khóa từ mật khẩu lặp 100.000 lần). */
export { sha512 } from '../../apps/sheet/protect';
import { sha512 } from '../../apps/sheet/protect';

const rol = (x: number, n: number) => (x << n) | (x >>> (32 - n));

/** đệm kiểu Merkle–Damgård 64 byte; be = độ dài viết big-endian (SHA-1) hay little-endian (MD5) */
function pad64(msg: Uint8Array, be: boolean): Uint8Array {
  const n = msg.length, len = ((n + 8) >> 6 << 6) + 64;
  const m = new Uint8Array(len); m.set(msg); m[n] = 0x80;
  const lo = (n * 8) >>> 0, hi = Math.floor(n / 0x20000000) >>> 0;
  for (let i = 0; i < 4; i++) {
    if (be) { m[len - 1 - i] = (lo >>> (8 * i)) & 255; m[len - 5 - i] = (hi >>> (8 * i)) & 255; }
    else { m[len - 8 + i] = (lo >>> (8 * i)) & 255; m[len - 4 + i] = (hi >>> (8 * i)) & 255; }
  }
  return m;
}

const W1 = new Int32Array(80);
export function sha1(msg: Uint8Array): Uint8Array {
  const m = pad64(msg, true);
  let h0 = 0x67452301, h1 = 0xefcdab89 | 0, h2 = 0x98badcfe | 0, h3 = 0x10325476, h4 = 0xc3d2e1f0 | 0;
  for (let p = 0; p < m.length; p += 64) {
    for (let i = 0; i < 16; i++) { const j = p + i * 4; W1[i] = (m[j] << 24) | (m[j + 1] << 16) | (m[j + 2] << 8) | m[j + 3]; }
    for (let i = 16; i < 80; i++) W1[i] = rol(W1[i - 3] ^ W1[i - 8] ^ W1[i - 14] ^ W1[i - 16], 1);
    let a = h0, b = h1, c = h2, d = h3, e = h4;
    for (let i = 0; i < 80; i++) {
      let f: number, k: number;
      if (i < 20) { f = (b & c) | (~b & d); k = 0x5a827999; }
      else if (i < 40) { f = b ^ c ^ d; k = 0x6ed9eba1; }
      else if (i < 60) { f = (b & c) | (b & d) | (c & d); k = 0x8f1bbcdc | 0; }
      else { f = b ^ c ^ d; k = 0xca62c1d6 | 0; }
      const t = (rol(a, 5) + f + e + k + W1[i]) | 0;
      e = d; d = c; c = rol(b, 30); b = a; a = t;
    }
    h0 = (h0 + a) | 0; h1 = (h1 + b) | 0; h2 = (h2 + c) | 0; h3 = (h3 + d) | 0; h4 = (h4 + e) | 0;
  }
  const out = new Uint8Array(20);
  [h0, h1, h2, h3, h4].forEach((h, i) => { out[i * 4] = h >>> 24; out[i * 4 + 1] = (h >>> 16) & 255; out[i * 4 + 2] = (h >>> 8) & 255; out[i * 4 + 3] = h & 255; });
  return out;
}

const MS = [7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 5, 9, 14, 20, 5, 9, 14, 20, 5, 9, 14, 20, 5, 9, 14, 20, 4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21];
const MK = Array.from({ length: 64 }, (_, i) => Math.floor(Math.abs(Math.sin(i + 1)) * 4294967296) | 0);
export function md5(msg: Uint8Array): Uint8Array {
  const m = pad64(msg, false);
  let a0 = 0x67452301, b0 = 0xefcdab89 | 0, c0 = 0x98badcfe | 0, d0 = 0x10325476;
  const X = new Int32Array(16);
  for (let p = 0; p < m.length; p += 64) {
    for (let i = 0; i < 16; i++) { const j = p + i * 4; X[i] = m[j] | (m[j + 1] << 8) | (m[j + 2] << 16) | (m[j + 3] << 24); }
    let a = a0, b = b0, c = c0, d = d0;
    for (let i = 0; i < 64; i++) {
      let f: number, g: number;
      if (i < 16) { f = (b & c) | (~b & d); g = i; }
      else if (i < 32) { f = (d & b) | (~d & c); g = (5 * i + 1) & 15; }
      else if (i < 48) { f = b ^ c ^ d; g = (3 * i + 5) & 15; }
      else { f = c ^ (b | ~d); g = (7 * i) & 15; }
      const t = d; d = c; c = b;
      b = (b + rol((a + f + MK[i] + X[g]) | 0, MS[i])) | 0; a = t;
    }
    a0 = (a0 + a) | 0; b0 = (b0 + b) | 0; c0 = (c0 + c) | 0; d0 = (d0 + d) | 0;
  }
  const out = new Uint8Array(16);
  [a0, b0, c0, d0].forEach((h, i) => { for (let k = 0; k < 4; k++) out[i * 4 + k] = (h >>> (8 * k)) & 255; });
  return out;
}

export type HashName = 'SHA1' | 'SHA512' | 'MD5' | 'SHA256' | 'SHA384';
export const HASH: Record<string, { fn: (b: Uint8Array) => Uint8Array; size: number; block: number }> = {
  SHA1: { fn: sha1, size: 20, block: 64 },
  SHA512: { fn: sha512, size: 64, block: 128 },
  MD5: { fn: md5, size: 16, block: 64 },
};
export const hashOf = (name: string) => {
  const h = HASH[name.replace(/-/g, '').toUpperCase()];
  if (!h) throw new Error(`Thuật toán băm ${name} chưa được hỗ trợ.`);
  return h;
};

export const concat = (...parts: Uint8Array[]) => {
  const out = new Uint8Array(parts.reduce((s, p) => s + p.length, 0)); let o = 0;
  for (const p of parts) { out.set(p, o); o += p.length; }
  return out;
};

export function hmac(name: string, key: Uint8Array, msg: Uint8Array): Uint8Array {
  const h = hashOf(name);
  let k = key.length > h.block ? h.fn(key) : key;
  const kk = new Uint8Array(h.block); kk.set(k); k = kk;
  const ipad = k.map((x) => x ^ 0x36), opad = k.map((x) => x ^ 0x5c);
  return h.fn(concat(opad, h.fn(concat(ipad, msg))));
}

export const utf16le = (s: string) => { const b = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); b[i * 2] = c & 255; b[i * 2 + 1] = c >> 8; } return b; };
export const u32le = (n: number) => new Uint8Array([n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]);
export const b64 = (b: Uint8Array) => { let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000)); return btoa(s); };
export const unb64 = (s: string) => Uint8Array.from(atob(s.replace(/\s+/g, '')), (c) => c.charCodeAt(0));
export const randomBytes = (n: number) => crypto.getRandomValues(new Uint8Array(n));
/** so sánh hai dãy byte */
export const eqBytes = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((x, i) => x === b[i]);

/** băm lặp kiểu Office: H0 = H(salt + pw), Hn = H(iterator + Hn-1) (mã hóa, iteratorFirst) hoặc H(Hn-1 + iterator) (mật khẩu sửa) */
export function iterHash(name: string, salt: Uint8Array, pw: Uint8Array, spin: number, iteratorFirst: boolean): Uint8Array {
  const h = hashOf(name);
  let x = h.fn(concat(salt, pw));
  const buf = new Uint8Array(x.length + 4);
  for (let i = 0; i < spin; i++) {
    if (iteratorFirst) { buf[0] = i & 255; buf[1] = (i >>> 8) & 255; buf[2] = (i >>> 16) & 255; buf[3] = (i >>> 24) & 255; buf.set(x, 4); }
    else { buf.set(x, 0); const o = x.length; buf[o] = i & 255; buf[o + 1] = (i >>> 8) & 255; buf[o + 2] = (i >>> 16) & 255; buf[o + 3] = (i >>> 24) & 255; }
    x = h.fn(buf);
  }
  return x;
}
