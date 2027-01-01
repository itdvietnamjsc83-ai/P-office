/* AES (128/192/256 bit) và RC4 thuần JS, đồng bộ, KHÔNG đệm – đúng cách tệp Office dùng:
   Agile mã hóa từng khối 4096 byte bằng AES-CBC không đệm, Standard dùng AES-ECB; WebCrypto không có hai chế độ này. */

const SBOX = new Uint8Array(256), INV = new Uint8Array(256);
const TE = [new Uint32Array(256), new Uint32Array(256), new Uint32Array(256), new Uint32Array(256)];
const TD = [new Uint32Array(256), new Uint32Array(256), new Uint32Array(256), new Uint32Array(256)];
const gmul = (a: number, b: number) => { let p = 0; while (b) { if (b & 1) p ^= a; a = (a << 1) ^ (a & 0x80 ? 0x11b : 0); b >>= 1; } return p & 255; };
(function init() {
  // S-box: nghịch đảo nhân trên GF(2^8) rồi biến đổi affine
  const exp = new Uint8Array(512), log = new Uint8Array(256);
  for (let i = 0, x = 1; i < 255; i++) { exp[i] = x; log[x] = i; x = gmul(x, 3); }
  for (let i = 255; i < 512; i++) exp[i] = exp[i - 255];
  for (let i = 0; i < 256; i++) {
    const inv = i ? exp[255 - log[i]] : 0;
    let s = inv; for (let k = 1; k < 5; k++) s ^= ((inv << k) | (inv >> (8 - k))) & 255;
    s ^= 0x63; SBOX[i] = s; INV[s] = i;
  }
  const rotr = (w: number) => ((w >>> 8) | (w << 24)) >>> 0;
  for (let x = 0; x < 256; x++) {
    const s = SBOX[x];
    let e = ((gmul(s, 2) << 24) | (s << 16) | (s << 8) | gmul(s, 3)) >>> 0;
    const si = INV[x];
    let d = ((gmul(si, 14) << 24) | (gmul(si, 9) << 16) | (gmul(si, 13) << 8) | gmul(si, 11)) >>> 0;
    for (let r = 0; r < 4; r++) { TE[r][x] = e; TD[r][x] = d; e = rotr(e); d = rotr(d); }
  }
})();

export interface AesKey { enc: Uint32Array; dec: Uint32Array; rounds: number }
export function aesKey(key: Uint8Array): AesKey {
  const nk = key.length / 4;
  if (![4, 6, 8].includes(nk)) throw new Error('Độ dài khóa AES không hợp lệ');
  const rounds = nk + 6, n = 4 * (rounds + 1);
  const w = new Uint32Array(n);
  for (let i = 0; i < nk; i++) w[i] = ((key[4 * i] << 24) | (key[4 * i + 1] << 16) | (key[4 * i + 2] << 8) | key[4 * i + 3]) >>> 0;
  let rcon = 1;
  for (let i = nk; i < n; i++) {
    let t = w[i - 1];
    if (i % nk === 0) {
      t = ((t << 8) | (t >>> 24)) >>> 0;
      t = ((SBOX[t >>> 24] << 24) | (SBOX[(t >>> 16) & 255] << 16) | (SBOX[(t >>> 8) & 255] << 8) | SBOX[t & 255]) >>> 0;
      t ^= rcon << 24; rcon = gmul(rcon, 2);
    } else if (nk > 6 && i % nk === 4) {
      t = ((SBOX[t >>> 24] << 24) | (SBOX[(t >>> 16) & 255] << 16) | (SBOX[(t >>> 8) & 255] << 8) | SBOX[t & 255]) >>> 0;
    }
    w[i] = (w[i - nk] ^ t) >>> 0;
  }
  // khóa giải mã (mật mã nghịch đảo tương đương): đảo thứ tự vòng, InvMixColumns cho các vòng giữa
  const dec = new Uint32Array(n);
  for (let r = 0; r <= rounds; r++) for (let c = 0; c < 4; c++) {
    const k = w[(rounds - r) * 4 + c];
    dec[r * 4 + c] = r === 0 || r === rounds ? k : (TD[0][SBOX[k >>> 24]] ^ TD[1][SBOX[(k >>> 16) & 255]] ^ TD[2][SBOX[(k >>> 8) & 255]] ^ TD[3][SBOX[k & 255]]) >>> 0;
  }
  return { enc: w, dec, rounds };
}

function block(k: Uint32Array, rounds: number, T: Uint32Array[], S: Uint8Array, inp: Uint8Array, ip: number, out: Uint8Array, op: number, decrypt: boolean) {
  let s0 = ((inp[ip] << 24) | (inp[ip + 1] << 16) | (inp[ip + 2] << 8) | inp[ip + 3]) ^ k[0];
  let s1 = ((inp[ip + 4] << 24) | (inp[ip + 5] << 16) | (inp[ip + 6] << 8) | inp[ip + 7]) ^ k[1];
  let s2 = ((inp[ip + 8] << 24) | (inp[ip + 9] << 16) | (inp[ip + 10] << 8) | inp[ip + 11]) ^ k[2];
  let s3 = ((inp[ip + 12] << 24) | (inp[ip + 13] << 16) | (inp[ip + 14] << 8) | inp[ip + 15]) ^ k[3];
  const [T0, T1, T2, T3] = T;
  let p = 4;
  for (let r = 1; r < rounds; r++, p += 4) {
    let t0, t1, t2, t3;
    if (!decrypt) {
      t0 = T0[s0 >>> 24] ^ T1[(s1 >>> 16) & 255] ^ T2[(s2 >>> 8) & 255] ^ T3[s3 & 255] ^ k[p];
      t1 = T0[s1 >>> 24] ^ T1[(s2 >>> 16) & 255] ^ T2[(s3 >>> 8) & 255] ^ T3[s0 & 255] ^ k[p + 1];
      t2 = T0[s2 >>> 24] ^ T1[(s3 >>> 16) & 255] ^ T2[(s0 >>> 8) & 255] ^ T3[s1 & 255] ^ k[p + 2];
      t3 = T0[s3 >>> 24] ^ T1[(s0 >>> 16) & 255] ^ T2[(s1 >>> 8) & 255] ^ T3[s2 & 255] ^ k[p + 3];
    } else {
      t0 = T0[s0 >>> 24] ^ T1[(s3 >>> 16) & 255] ^ T2[(s2 >>> 8) & 255] ^ T3[s1 & 255] ^ k[p];
      t1 = T0[s1 >>> 24] ^ T1[(s0 >>> 16) & 255] ^ T2[(s3 >>> 8) & 255] ^ T3[s2 & 255] ^ k[p + 1];
      t2 = T0[s2 >>> 24] ^ T1[(s1 >>> 16) & 255] ^ T2[(s0 >>> 8) & 255] ^ T3[s3 & 255] ^ k[p + 2];
      t3 = T0[s3 >>> 24] ^ T1[(s2 >>> 16) & 255] ^ T2[(s1 >>> 8) & 255] ^ T3[s0 & 255] ^ k[p + 3];
    }
    s0 = t0; s1 = t1; s2 = t2; s3 = t3;
  }
  // vòng cuối: chỉ thế byte + dịch hàng + cộng khóa (giải mã dịch hàng theo chiều ngược lại)
  const st = [s0, s1, s2, s3], sh = decrypt ? 3 : 1;
  for (let c = 0; c < 4; c++) {
    const a = st[c], b = st[(c + sh) & 3], cc = st[(c + 2) & 3], d = st[(c + 3 * sh) & 3];
    const v = ((S[a >>> 24] << 24) | (S[(b >>> 16) & 255] << 16) | (S[(cc >>> 8) & 255] << 8) | S[d & 255]) ^ k[p + c];
    out[op + c * 4] = v >>> 24; out[op + c * 4 + 1] = (v >>> 16) & 255; out[op + c * 4 + 2] = (v >>> 8) & 255; out[op + c * 4 + 3] = v & 255;
  }
}

const need16 = (n: number) => { if (n % 16) throw new Error('Dữ liệu mã hóa không chia hết cho 16 byte'); };
export function aesEcb(key: AesKey, data: Uint8Array, decrypt: boolean): Uint8Array {
  need16(data.length);
  const out = new Uint8Array(data.length);
  for (let i = 0; i < data.length; i += 16) block(decrypt ? key.dec : key.enc, key.rounds, decrypt ? TD : TE, decrypt ? INV : SBOX, data, i, out, i, decrypt);
  return out;
}
export function aesCbc(key: AesKey, iv: Uint8Array, data: Uint8Array, decrypt: boolean): Uint8Array {
  need16(data.length);
  const out = new Uint8Array(data.length);
  const prev = iv.slice(0, 16), tmp = new Uint8Array(16);
  for (let i = 0; i < data.length; i += 16) {
    if (decrypt) {
      block(key.dec, key.rounds, TD, INV, data, i, out, i, true);
      for (let j = 0; j < 16; j++) out[i + j] ^= prev[j];
      prev.set(data.subarray(i, i + 16));
    } else {
      for (let j = 0; j < 16; j++) tmp[j] = data[i + j] ^ prev[j];
      block(key.enc, key.rounds, TE, SBOX, tmp, 0, out, i, false);
      prev.set(out.subarray(i, i + 16));
    }
  }
  return out;
}

/** RC4: trả về hàm biến đổi (mã hóa = giải mã) giữ trạng thái giữa các lần gọi */
export function rc4(key: Uint8Array) {
  const S = new Uint8Array(256); for (let i = 0; i < 256; i++) S[i] = i;
  for (let i = 0, j = 0; i < 256; i++) { j = (j + S[i] + key[i % key.length]) & 255; const t = S[i]; S[i] = S[j]; S[j] = t; }
  let i = 0, j = 0;
  return (data: Uint8Array, out = new Uint8Array(data.length)) => {
    for (let n = 0; n < data.length; n++) {
      i = (i + 1) & 255; j = (j + S[i]) & 255; const t = S[i]; S[i] = S[j]; S[j] = t;
      out[n] = data[n] ^ S[(S[i] + S[j]) & 255];
    }
    return out;
  };
}
