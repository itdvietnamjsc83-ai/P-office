/* Mật khẩu mở tệp Office (MS-OFFCRYPTO / ECMA-376 phần 2):
   - Đọc: Agile (Office 2010 trở đi), Standard (Office 2007, AES-ECB) – tệp ghép chứa EncryptionInfo + EncryptedPackage.
   - Ghi: Agile như Office 2016–365 (AES-256-CBC, SHA-512 lặp 100.000 lần, khối 4096 byte, HMAC toàn vẹn) kèm \x06DataSpaces. */
import { readCfb, isCfb, type Cfb } from './cfb';
import { writeCfb } from './cfb-write';
import { aesKey, aesCbc, aesEcb } from '../../shell/crypto/cipher';
import { hashOf, iterHash, hmac, concat, utf16le, u32le, b64, unb64, randomBytes, eqBytes, sha1 } from '../../shell/crypto/hash';

export class WrongPassword extends Error { constructor() { super('Mật khẩu không đúng.'); this.name = 'WrongPassword'; } }
export class UnsupportedCrypto extends Error { constructor(m: string) { super(m); this.name = 'UnsupportedCrypto'; } }

/** tệp ghép có phải tệp OOXML được mã hóa bằng mật khẩu không */
export const isEncryptedOoxml = (c: Cfb) => !!c.readPath('EncryptionInfo') && !!c.readPath('EncryptedPackage');
export function sniffEncrypted(buf: ArrayBuffer | Uint8Array): boolean {
  const b = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  if (!isCfb(b)) return false;
  try { return isEncryptedOoxml(readCfb(b)); } catch { return false; }
}

const BK = {
  verifierInput: [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79],
  verifierHash: [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e],
  keyValue: [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6],
  hmacKey: [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6],
  hmacValue: [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33],
};
/** cắt hoặc đệm 0x36 tới đủ n byte (MS-OFFCRYPTO 2.3.4.12) */
const fit = (b: Uint8Array, n: number) => { if (b.length >= n) return b.slice(0, n); const o = new Uint8Array(n).fill(0x36); o.set(b); return o; };
const padTo = (b: Uint8Array, bs: number) => { const n = Math.ceil(b.length / bs) * bs || bs; if (n === b.length) return b; const o = new Uint8Array(n); o.set(b); return o; };
const u64le = (dv: DataView, o: number) => dv.getUint32(o, true) + dv.getUint32(o + 4, true) * 0x100000000;

interface KeyData { saltSize: number; blockSize: number; keyBits: number; hashSize: number; cipher: string; chaining: string; hash: string; salt: Uint8Array }
interface PwKey extends KeyData { spin: number; vInput: Uint8Array; vHash: Uint8Array; keyValue: Uint8Array }

function parseAgile(xml: string) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const kd = doc.getElementsByTagNameNS('*', 'keyData')[0];
  const di = doc.getElementsByTagNameNS('*', 'dataIntegrity')[0];
  const ek = Array.from(doc.getElementsByTagNameNS('*', 'encryptedKey')).find((e) => e.hasAttribute('spinCount'));
  if (!kd || !ek) throw new UnsupportedCrypto('Tệp được bảo vệ bằng chứng thư số, chưa mở được bằng mật khẩu.');
  const kdOf = (e: Element): KeyData => ({
    saltSize: +e.getAttribute('saltSize')!, blockSize: +e.getAttribute('blockSize')!, keyBits: +e.getAttribute('keyBits')!, hashSize: +e.getAttribute('hashSize')!,
    cipher: e.getAttribute('cipherAlgorithm') ?? 'AES', chaining: e.getAttribute('cipherChaining') ?? 'ChainingModeCBC', hash: e.getAttribute('hashAlgorithm') ?? 'SHA1', salt: unb64(e.getAttribute('saltValue') ?? ''),
  });
  const pk: PwKey = { ...kdOf(ek), spin: +ek.getAttribute('spinCount')!, vInput: unb64(ek.getAttribute('encryptedVerifierHashInput')!), vHash: unb64(ek.getAttribute('encryptedVerifierHashValue')!), keyValue: unb64(ek.getAttribute('encryptedKeyValue')!) };
  for (const k of [kdOf(kd), pk]) {
    if (k.cipher !== 'AES') throw new UnsupportedCrypto(`Thuật toán mã hóa ${k.cipher} chưa được hỗ trợ.`);
    if (k.chaining !== 'ChainingModeCBC') throw new UnsupportedCrypto(`Chế độ ${k.chaining} chưa được hỗ trợ.`);
  }
  return { keyData: kdOf(kd), pw: pk, hmacKey: di ? unb64(di.getAttribute('encryptedHmacKey') ?? '') : null, hmacValue: di ? unb64(di.getAttribute('encryptedHmacValue') ?? '') : null };
}

/** khóa từ mật khẩu cho một blockKey (Agile) */
const agileKey = (h: Uint8Array, k: KeyData, bk: number[]) => fit(hashOf(k.hash).fn(concat(h, Uint8Array.from(bk))), k.keyBits / 8);
const agileIv = (k: KeyData, salt: Uint8Array, bk?: Uint8Array) => fit(bk ? hashOf(k.hash).fn(concat(salt, bk)) : salt, k.blockSize);

/** giải mã/mã hóa EncryptedPackage theo từng đoạn 4096 byte (IV = H(salt + số đoạn)) */
function agilePackage(key: Uint8Array, kd: KeyData, data: Uint8Array, decrypt: boolean): Uint8Array {
  const ak = aesKey(key), out = new Uint8Array(data.length);
  for (let i = 0, seg = 0; i < data.length; i += 4096, seg++) {
    const part = data.subarray(i, Math.min(i + 4096, data.length));
    out.set(aesCbc(ak, agileIv(kd, kd.salt, u32le(seg)), part, decrypt), i);
  }
  return out;
}

function decryptAgile(info: Uint8Array, pkg: Uint8Array, password: string): Uint8Array {
  const xml = new TextDecoder().decode(info.subarray(8));
  const a = parseAgile(xml), p = a.pw;
  const h = iterHash(p.hash, p.salt, utf16le(password), p.spin, true);
  const iv = fit(p.salt, p.blockSize);
  const vIn = aesCbc(aesKey(agileKey(h, p, BK.verifierInput)), iv, p.vInput, true).subarray(0, p.saltSize);
  const vH = aesCbc(aesKey(agileKey(h, p, BK.verifierHash)), iv, p.vHash, true).subarray(0, p.hashSize);
  if (!eqBytes(hashOf(p.hash).fn(vIn), vH)) throw new WrongPassword();
  const secret = aesCbc(aesKey(agileKey(h, p, BK.keyValue)), iv, p.keyValue, true).subarray(0, a.keyData.keyBits / 8);
  // toàn vẹn: HMAC của cả luồng EncryptedPackage
  if (a.hmacKey?.length && a.hmacValue?.length) {
    const kd = a.keyData, ak = aesKey(secret);
    const hk = aesCbc(ak, agileIv(kd, kd.salt, Uint8Array.from(BK.hmacKey)), a.hmacKey, true).subarray(0, kd.hashSize);
    const hv = aesCbc(ak, agileIv(kd, kd.salt, Uint8Array.from(BK.hmacValue)), a.hmacValue, true).subarray(0, kd.hashSize);
    if (!eqBytes(hmac(kd.hash, hk, pkg), hv)) throw new Error('Tệp có mật khẩu bị hỏng hoặc đã bị sửa đổi (sai mã toàn vẹn).');
  }
  const dv = new DataView(pkg.buffer, pkg.byteOffset, pkg.byteLength);
  const size = u64le(dv, 0);
  const enc = pkg.subarray(8, 8 + Math.floor((pkg.length - 8) / 16) * 16);
  return agilePackage(secret, a.keyData, enc, true).subarray(0, size);
}

/** Standard (Office 2007): SHA-1 lặp 50.000 lần, AES-ECB */
function decryptStandard(info: Uint8Array, pkg: Uint8Array, password: string): Uint8Array {
  const dv = new DataView(info.buffer, info.byteOffset, info.byteLength);
  const flags = dv.getUint32(4, true), hdrSize = dv.getUint32(8, true);
  const h0 = 12;
  const algId = dv.getUint32(h0 + 8, true), keyBits = dv.getUint32(h0 + 16, true) || 128;
  if (!(flags & 0x20) || (algId !== 0x660e && algId !== 0x660f && algId !== 0x6610 && algId !== 0)) throw new UnsupportedCrypto('Kiểu mã hóa RC4 trong tệp Office 2007 chưa được hỗ trợ.');
  let o = h0 + hdrSize;
  const saltSize = dv.getUint32(o, true); o += 4;
  const salt = info.slice(o, o + saltSize); o += saltSize;
  const encVerifier = info.slice(o, o + 16); o += 16;
  o += 4; // verifierHashSize (20)
  const encVerifierHash = info.slice(o, o + 32);
  // khóa: H0 = SHA1(salt + pw), Hn = SHA1(i + Hn-1), Hfinal = SHA1(Hn + 0) rồi dẫn xuất theo CryptDeriveKey
  const h = iterHash('SHA1', salt, utf16le(password), 50000, true);
  const hf = sha1(concat(h, u32le(0)));
  const x1 = sha1(new Uint8Array(64).map((_, i) => 0x36 ^ (hf[i] ?? 0)));
  const x2 = sha1(new Uint8Array(64).map((_, i) => 0x5c ^ (hf[i] ?? 0)));
  const key = concat(x1, x2).subarray(0, keyBits / 8);
  const ak = aesKey(key);
  const verifier = aesEcb(ak, encVerifier, true);
  const vh = aesEcb(ak, encVerifierHash, true).subarray(0, 20);
  if (!eqBytes(sha1(verifier), vh)) throw new WrongPassword();
  const pdv = new DataView(pkg.buffer, pkg.byteOffset, pkg.byteLength);
  const size = u64le(pdv, 0);
  const enc = pkg.subarray(8, 8 + Math.floor((pkg.length - 8) / 16) * 16);
  return aesEcb(ak, enc, true).subarray(0, size);
}

/** Giải mã tệp OOXML có mật khẩu → gói ZIP (.docx/.xlsx/.pptx). Sai mật khẩu → WrongPassword. */
export function decryptOoxml(buf: ArrayBuffer | Uint8Array, password: string): ArrayBuffer {
  const c = readCfb(buf);
  const info = c.readPath('EncryptionInfo'), pkg = c.readPath('EncryptedPackage');
  if (!info || !pkg) throw new Error('Tệp không có phần mã hóa.');
  const major = info[0] | (info[1] << 8), minor = info[2] | (info[3] << 8);
  let out: Uint8Array;
  if (major === 4 && minor === 4) out = decryptAgile(info, pkg, password);
  else if ((major === 2 || major === 3 || major === 4) && minor === 2) out = decryptStandard(info, pkg, password);
  else throw new UnsupportedCrypto(`Kiểu mã hóa ${major}.${minor} chưa được hỗ trợ.`);
  if (out[0] !== 0x50 || out[1] !== 0x4b) throw new WrongPassword();
  return out.slice().buffer;
}

const hex = (s: string) => Uint8Array.from(s.match(/../g)!.map((x) => parseInt(x, 16)));
const DS = {
  version: '3c0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e004400610074006100530070006100630065007300010000000100000001000000',
  primary: '58000000010000004c0000007b00460046003900410033004600300033002d0035003600450046002d0034003600310033002d0042004400440035002d003500410034003100430031004400300037003200340036007d004e0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e0045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d00000001000000010000000100000000000000000000000000000004000000',
  map: '08000000010000006800000001000000000000002000000045006e0063007200790070007400650064005000610063006b00610067006500320000005300740072006f006e00670045006e006300720079007000740069006f006e004400610074006100530070006100630065000000',
  strong: '0800000001000000320000005300740072006f006e00670045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d000000',
};

let pwCache: { password: string; spin: number; salt: Uint8Array; h: Uint8Array } | null = null;
/** Mã hóa gói ZIP bằng mật khẩu theo Agile (như Office 2016–365) → tệp ghép */
export function encryptOoxml(zip: Uint8Array | ArrayBuffer, password: string, spin = 100000): Uint8Array {
  const data = zip instanceof Uint8Array ? zip : new Uint8Array(zip);
  const kd: KeyData = { saltSize: 16, blockSize: 16, keyBits: 256, hashSize: 64, cipher: 'AES', chaining: 'ChainingModeCBC', hash: 'SHA512', salt: randomBytes(16) };
  // khóa từ mật khẩu (100.000 vòng băm) tính một lần cho mỗi mật khẩu trong phiên – lưu nhiều lần / tự lưu không phải chờ lại
  if (!pwCache || pwCache.password !== password || pwCache.spin !== spin) { const salt = randomBytes(16); pwCache = { password, spin, salt, h: iterHash('SHA512', salt, utf16le(password), spin, true) }; }
  const pw: KeyData = { ...kd, salt: pwCache.salt };
  const secret = randomBytes(32);
  // gói: 8 byte độ dài + dữ liệu đệm tới bội 16, mã hóa theo đoạn 4096
  const plain = padTo(data, 16);
  const pkg = concat(new Uint8Array(8), agilePackage(secret, kd, plain, false));
  new DataView(pkg.buffer).setUint32(0, data.length, true);
  new DataView(pkg.buffer).setUint32(4, Math.floor(data.length / 0x100000000), true);
  // toàn vẹn
  const ak = aesKey(secret);
  const hk = randomBytes(64);
  const encHk = aesCbc(ak, agileIv(kd, kd.salt, Uint8Array.from(BK.hmacKey)), hk, false);
  const encHv = aesCbc(ak, agileIv(kd, kd.salt, Uint8Array.from(BK.hmacValue)), hmac('SHA512', hk, pkg), false);
  // khóa theo mật khẩu
  const h = pwCache.h;
  const iv = pw.salt;
  const vIn = randomBytes(16);
  const encVIn = aesCbc(aesKey(agileKey(h, pw, BK.verifierInput)), iv, vIn, false);
  const encVH = aesCbc(aesKey(agileKey(h, pw, BK.verifierHash)), iv, hashOf('SHA512').fn(vIn), false);
  const encKey = aesCbc(aesKey(agileKey(h, pw, BK.keyValue)), iv, secret, false);
  const common = 'blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"';
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    + '<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">'
    + `<keyData saltSize="16" ${common} saltValue="${b64(kd.salt)}"/>`
    + `<dataIntegrity encryptedHmacKey="${b64(encHk)}" encryptedHmacValue="${b64(encHv)}"/>`
    + '<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">'
    + `<p:encryptedKey spinCount="${spin}" saltSize="16" ${common} saltValue="${b64(pw.salt)}" encryptedVerifierHashInput="${b64(encVIn)}" encryptedVerifierHashValue="${b64(encVH)}" encryptedKeyValue="${b64(encKey)}"/>`
    + '</keyEncryptor></keyEncryptors></encryption>';
  const info = concat(new Uint8Array([4, 0, 4, 0, 0x40, 0, 0, 0]), new TextEncoder().encode(xml));
  return writeCfb([
    { path: 'EncryptionInfo', data: info },
    { path: 'EncryptedPackage', data: pkg },
    { path: '\x06DataSpaces/Version', data: hex(DS.version) },
    { path: '\x06DataSpaces/DataSpaceMap', data: hex(DS.map) },
    { path: '\x06DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace', data: hex(DS.strong) },
    { path: '\x06DataSpaces/TransformInfo/StrongEncryptionTransform/\x06Primary', data: hex(DS.primary) },
  ]);
}
