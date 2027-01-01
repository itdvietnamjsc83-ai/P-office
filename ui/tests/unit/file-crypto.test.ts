/* Mật khẩu mở tệp (Mục 7.11): giải mã tệp Office thật (mẫu Apache POI), mã hóa – giải mã khứ hồi, công cụ ngoài đọc được tệp P.Office mã hóa */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdtempSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { decryptOoxml, encryptOoxml, sniffEncrypted, WrongPassword } from '../../src/apps/ooxml/office-crypto';
import { readCfb } from '../../src/apps/ooxml/cfb';
import { aesKey, aesCbc, aesEcb } from '../../src/shell/crypto/cipher';
import { sha1, md5, sha512, hmac } from '../../src/shell/crypto/hash';

const fx = (n: string) => new Uint8Array(readFileSync(join(__dirname, '../fixtures/crypto', n)));
const hex = (b: Uint8Array) => Array.from(b, (x) => x.toString(16).padStart(2, '0')).join('');
const unhex = (s: string) => Uint8Array.from(s.match(/../g)!.map((x) => parseInt(x, 16)));
const enc = (s: string) => new TextEncoder().encode(s);
const hasPy = (() => { try { execFileSync('python3', ['-c', 'import msoffcrypto'], { stdio: 'ignore' }); return true; } catch { return false; } })();

describe('hàm băm và AES', () => {
  it('SHA-1, MD5, SHA-512, HMAC theo vectơ chuẩn', () => {
    expect(hex(sha1(enc('abc')))).toBe('a9993e364706816aba3e25717850c26c9cd0d89d');
    expect(hex(md5(enc('abc')))).toBe('900150983cd24fb0d6963f7d28e17f72');
    expect(hex(sha1(new Uint8Array(1000).fill(97)))).toBe('291e9a6c66994949b57ba5e650361e98fc36b1ba');
    expect(hex(sha512(enc('abc'))).slice(0, 16)).toBe('ddaf35a193617aba');
    expect(hex(hmac('SHA1', enc('key'), enc('The quick brown fox jumps over the lazy dog')))).toBe('de7c9b85b8b78aa6bc8a7a36f70a90701c9db4d9');
  });
  it('AES-128/256 theo FIPS-197, CBC hai chiều', () => {
    const pt = unhex('00112233445566778899aabbccddeeff');
    const k128 = aesKey(unhex('000102030405060708090a0b0c0d0e0f'));
    expect(hex(aesEcb(k128, pt, false))).toBe('69c4e0d86a7b0430d8cdb78070b4c55a');
    expect(hex(aesEcb(k128, unhex('69c4e0d86a7b0430d8cdb78070b4c55a'), true))).toBe(hex(pt));
    const k256 = aesKey(unhex('000102030405060708090a0b0c0d0e0f101112131415161718191a1b1c1d1e1f'));
    expect(hex(aesEcb(k256, pt, false))).toBe('8ea2b7ca516745bfeafc49904b496089');
    expect(hex(aesEcb(k256, unhex('8ea2b7ca516745bfeafc49904b496089'), true))).toBe(hex(pt));
    const iv = new Uint8Array(16).fill(7), data = new Uint8Array(4096).map((_, i) => i * 7);
    expect(hex(aesCbc(k256, iv, aesCbc(k256, iv, data, false), true))).toBe(hex(data));
  });
});

describe('giải mã tệp OOXML có mật khẩu (mẫu Office thật)', () => {
  const cases: [string, string][] = [
    ['60320-protected.xlsx', 'Test001!!'], // Agile SHA-512
    ['protected_sha512.xlsx', 'this is a test'],
    ['bug53475-password-is-solrcell.docx', 'solrcell'], // Standard (Office 2007)
    ['protected_passtika.xlsx', 'tika'],
    ['protect.xlsx', 'VelvetSweatshop'],
  ];
  for (const [f, pw] of cases) it(`${f}`, () => {
    const b = fx(f);
    expect(sniffEncrypted(b)).toBe(true);
    const z = new Uint8Array(decryptOoxml(b, pw));
    expect(String.fromCharCode(z[0], z[1])).toBe('PK');
    expect(() => decryptOoxml(b, pw + 'x')).toThrow(WrongPassword);
  });
});

describe('mã hóa Agile của P.Office', () => {
  it('khứ hồi và cấu trúc tệp ghép như Office', () => {
    const zip = readFileSync(join(__dirname, '../fixtures/sample1.docx'));
    const out = encryptOoxml(zip, 'Mật khẩu 123', 1000);
    const c = readCfb(out);
    expect(c.paths()).toEqual(expect.arrayContaining(['encryptioninfo', 'encryptedpackage', '\x06dataspaces/version', '\x06dataspaces/transforminfo/strongencryptiontransform/\x06primary']));
    expect(hex(new Uint8Array(decryptOoxml(out, 'Mật khẩu 123')))).toBe(hex(new Uint8Array(zip)));
    expect(() => decryptOoxml(out, 'sai')).toThrow(WrongPassword);
  });
  it.runIf(hasPy)('msoffcrypto-tool giải mã được tệp P.Office mã hóa; P.Office giải mã được tệp msoffcrypto mã hóa', () => {
    const dir = mkdtempSync(join(tmpdir(), 'pocrypt-'));
    const zip = readFileSync(join(__dirname, '../fixtures/sample1.xlsx'));
    writeFileSync(join(dir, 'a.xlsx'), encryptOoxml(zip, 'Abc@2026'));
    execFileSync('python3', ['-m', 'msoffcrypto', '-p', 'Abc@2026', join(dir, 'a.xlsx'), join(dir, 'a-plain.xlsx')]);
    expect(hex(readFileSync(join(dir, 'a-plain.xlsx')))).toBe(hex(new Uint8Array(zip)));
    execFileSync('python3', ['-m', 'msoffcrypto', '-e', '-p', 'Xin chào', join(__dirname, '../fixtures/sample1.pptx'), join(dir, 'b.pptx')]);
    const z = new Uint8Array(decryptOoxml(readFileSync(join(dir, 'b.pptx')), 'Xin chào'));
    expect(hex(z)).toBe(hex(new Uint8Array(readFileSync(join(__dirname, '../fixtures/sample1.pptx')))));
  });
});

describe('giải mã tệp 97–2003 có mật khẩu (mẫu Office thật)', async () => {
  const { decryptLegacy, legacyEncrypted } = await import('../../src/apps/ooxml/legacy-crypto');
  const JSZip = (await import('jszip')).default;
  const text = async (zip: ArrayBuffer, part: RegExp) => {
    const z = await JSZip.loadAsync(zip); let s = '';
    for (const n of Object.keys(z.files).filter((n) => part.test(n)).sort()) s += await z.file(n)!.async('string');
    return s.replace(/<[^>]+>/g, ' ');
  };
  it('.doc RC4 CryptoAPI và RC4', async () => {
    const { docToDocx } = await import('../../src/apps/writer/doc-read');
    for (const [f, pw] of [['password_password_cryptoapi.doc', 'password'], ['password_tika_binaryrc4.doc', 'tika']]) {
      const b = fx(f);
      expect(legacyEncrypted(readCfb(b))).toBe('doc');
      expect(() => decryptLegacy(b, 'sai')).toThrow(WrongPassword);
      const plain = decryptLegacy(b, pw);
      expect(legacyEncrypted(readCfb(plain))).toBe(null);
      const r = await docToDocx(plain);
      const t = await text(r.docx, /word\/document\.xml/);
      expect(t.replace(/\s+/g, ' ').trim().length).toBeGreaterThan(10);
      if (f.includes('tika')) expect(t).toMatch(/This is an encrypted Word/);
    }
  });
  it('.xls RC4 CryptoAPI và RC4', async () => {
    const { xlsToXlsx } = await import('../../src/apps/sheet/xls');
    for (const [f, pw, want] of [['password.xls', 'password', /ZIP bomb/], ['35897-type4.xls', 'freedom', /hello there/]] as const) {
      const b = fx(f);
      expect(legacyEncrypted(readCfb(b))).toBe('xls');
      expect(() => decryptLegacy(b, 'sai')).toThrow(WrongPassword);
      const r = await xlsToXlsx(decryptLegacy(b, pw));
      const t = await text(r.xlsx, /sharedStrings|sheet\d+\.xml/);
      expect(t).toMatch(want);
    }
  });
  it('.ppt RC4 CryptoAPI', async () => {
    const { pptToPptx } = await import('../../src/apps/slide/ppt-read');
    for (const f of ['Password_Protected-hello.ppt', 'Password_Protected-np-hello.ppt']) {
      const b = fx(f);
      expect(legacyEncrypted(readCfb(b))).toBe('ppt');
      expect(() => decryptLegacy(b, 'sai')).toThrow(WrongPassword);
      const r = await pptToPptx(decryptLegacy(b, 'hello'));
      const t = await text(r.pptx, /ppt\/slides\/slide\d+\.xml/);
      expect(t).toMatch(/This is a protected document/);
    }
  });
});

describe('mật khẩu sửa và khuyên mở chỉ đọc', async () => {
  const fp = await import('../../src/shell/fileprot');
  it('khóa kiểu Word 97 trước khi băm (ví dụ của Microsoft: "Example" → 7EEDCE64)', () => {
    expect(fp.wordLegacyKey('Example')).toBe('7EEDCE64');
  });
  it('mật khẩu sửa trong tệp Word thật (w:writeProtection SHA-1, 50.000 vòng) kiểm tra đúng', async () => {
    const r = await fp.readProt(decryptOoxml(fx('bug53475-password-is-solrcell.docx'), 'solrcell'), 'writer');
    expect(r.modify).toMatchObject({ alg: 'SHA-1', spin: 50000 });
    expect(fp.checkModify('writer', r.modify!, 'solrcell')).toBe(true);
    expect(fp.checkModify('writer', r.modify!, 'Solrcell')).toBe(false);
  });
  for (const [kind, f] of [['writer', 'sample1.docx'], ['sheet', 'sample1.xlsx'], ['slide', 'sample1.pptx']] as const) it(`${kind}: ghi – đọc lại – kiểm tra – gỡ`, async () => {
    const zip = new Uint8Array(readFileSync(join(__dirname, '../fixtures', f)));
    const modify = fp.makeModify(kind, 'sửa@1');
    const sealed = await fp.sealFile(zip, kind, { open: null, modify, readOnlyRec: kind !== 'slide' });
    const r = await fp.readProt(sealed, kind);
    expect(r.modify?.value).toBe(modify.value);
    expect(r.readOnlyRec).toBe(kind !== 'slide');
    expect(fp.checkModify(kind, r.modify!, 'sửa@1')).toBe(true);
    expect(fp.checkModify(kind, r.modify!, 'sua@1')).toBe(false);
    // gỡ: không còn thẻ, tệp vẫn hợp lệ
    const clean = await fp.sealFile(sealed, kind, fp.NO_PROT);
    expect((await fp.readProt(clean, kind)).modify).toBe(null);
    // kèm mật khẩu mở: thành tệp ghép mã hóa, giải mã ra đúng gói đã ghi mật khẩu sửa
    const enc = await fp.sealFile(zip, kind, { open: 'mở', modify, readOnlyRec: false });
    expect(sniffEncrypted(enc)).toBe(true);
    expect((await fp.readProt(decryptOoxml(enc, 'mở'), kind)).modify?.value).toBe(modify.value);
  });
});
