import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { createHash, randomBytes } from 'node:crypto';
import { join } from 'node:path';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { defaultSetup, type SheetData } from '../../src/apps/sheet/model';
import { DEFAULT_ALLOW, checkPassword, hashPassword, legacyHash, protViolation, protXml, readProt, sha512 } from '../../src/apps/sheet/protect';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const hex = (b: Uint8Array) => Buffer.from(b).toString('hex');

describe('Bảo vệ trang tính như Excel', () => {
  it('SHA-512 thuần JS đúng như node:crypto ở mọi độ dài', () => {
    for (const n of [0, 1, 55, 68, 111, 112, 127, 128, 129, 255, 256, 1000]) {
      const b = new Uint8Array(randomBytes(n));
      expect(hex(sha512(b))).toBe(createHash('sha512').update(b).digest('hex'));
    }
  });
  it('mật khẩu: SHA-512 lặp như Excel 2013+, băm 16 bit kiểu cũ', () => {
    const salt = new Uint8Array(16).fill(7);
    // tự tính lại bằng node:crypto theo đặc tả (hash rồi số lặp little-endian)
    let h = createHash('sha512').update(Buffer.concat([Buffer.from(salt), Buffer.from('mật khẩu', 'utf16le')])).digest();
    for (let i = 0; i < 1000; i++) { const it = Buffer.alloc(4); it.writeUInt32LE(i); h = createHash('sha512').update(Buffer.concat([h, it])).digest(); }
    expect(hashPassword('mật khẩu', salt, 1000).value).toBe(h.toString('base64'));
    expect(legacyHash('password')).toBe('83AF');
    const p = { allow: DEFAULT_ALLOW, hash: hashPassword('abc', salt, 1000) };
    expect(checkPassword(p, 'abc')).toBe(true);
    expect(checkPassword(p, 'Abc')).toBe(false);
    expect(checkPassword({ allow: [], pw: legacyHash('xyz') }, 'xyz')).toBe(true);
    expect(checkPassword({ allow: [] }, '')).toBe(true);
  });
  it('thuộc tính <sheetProtection>: mặc định Excel, quyền cho phép, đọc lại', () => {
    expect(protXml({ allow: DEFAULT_ALLOW })).toBe('<sheetProtection sheet="1" objects="1" scenarios="1"/>');
    const x = protXml({ allow: ['selectLockedCells', 'selectUnlockedCells', 'formatCells', 'insertRows', 'sort'] });
    expect(x).toContain('formatCells="0"'); expect(x).toContain('insertRows="0"'); expect(x).toContain('sort="0"');
    const attrs = Object.fromEntries([...x.matchAll(/(\w+)="([^"]*)"/g)].map((m) => [m[1], m[2]]));
    expect(readProt((n) => attrs[n] ?? null).allow).toEqual(['selectLockedCells', 'selectUnlockedCells', 'formatCells', 'insertRows', 'sort']);
  });
  it('kiểm tra sửa đổi: ô đã khóa, ô bỏ khóa, định dạng, độ rộng cột', () => {
    const base: SheetData = { name: 'T', setup: defaultSetup(), protected: true, prot: { allow: DEFAULT_ALLOW }, cells: { A1: { v: '1' }, B1: { v: '', s: { unlocked: true } } } };
    const edit = (f: (s: SheetData) => void) => { const n = structuredClone(base); f(n); return protViolation(base, n, null); };
    expect(edit((s) => { s.cells.A1 = { v: '2' }; })).toBeTruthy();
    expect(edit((s) => { s.cells.B1 = { v: 'x', s: { unlocked: true } }; })).toBeNull();
    expect(edit((s) => { s.cells.B1 = { v: '', s: { unlocked: true, b: true } }; })).toBeTruthy();
    expect(edit((s) => { s.colW = { 0: 50 }; })).toBeTruthy();
    expect(edit((s) => { s.color = '#ff0000'; s.setup = { ...s.setup, orient: 'landscape' }; })).toBeNull();
    base.prot = { allow: [...DEFAULT_ALLOW, 'formatCells', 'formatColumns'] };
    expect(edit((s) => { s.cells.A1 = { v: '1', s: { fill: '#ff0000' } }; s.colW = { 0: 50 }; })).toBeNull();
  });
  it('XLSX: ghi bảo vệ + mật khẩu + ô bỏ khóa/ẩn công thức; openpyxl và P.Office đọc lại', async () => {
    const s: SheetData = { name: 'Bảo vệ', setup: defaultSetup(), protected: true, prot: { allow: [...DEFAULT_ALLOW, 'formatColumns', 'autoFilter'], hash: hashPassword('123', undefined, 1000) },
      cells: { A1: { v: 'Khóa' }, B1: { v: 'Nhập', s: { unlocked: true } }, C1: { v: '=1+1', s: { fhide: true } } } };
    const out = await writeXlsx([s], { active: 0 });
    const p = join(OUT, 'protect.xlsx'); writeFileSync(p, out);
    const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import json, sys
from openpyxl import load_workbook
ws = load_workbook(sys.argv[1]).active
pr = ws.protection
print(json.dumps({'sheet': pr.sheet, 'formatColumns': pr.formatColumns, 'formatCells': pr.formatCells, 'autoFilter': pr.autoFilter, 'alg': pr.algorithmName, 'spin': pr.spinCount,
  'A1': ws['A1'].protection.locked, 'B1': ws['B1'].protection.locked, 'C1': ws['C1'].protection.hidden}))
`, p]).toString());
    expect(info).toMatchObject({ sheet: true, formatColumns: false, formatCells: true, autoFilter: false, alg: 'SHA-512', spin: 1000, A1: true, B1: false, C1: true });
    const again = (await readXlsx(toBuf(out))).book[0];
    expect(again.protected).toBe(true);
    expect(again.prot?.allow).toEqual(['selectLockedCells', 'selectUnlockedCells', 'formatColumns', 'autoFilter']);
    expect(checkPassword(again.prot!, '123')).toBe(true);
    expect(again.cells.B1.s?.unlocked).toBe(true);
    expect(again.cells.C1.s?.fhide).toBe(true);
    expect(again.cells.A1.s?.unlocked).toBeUndefined();
  });
});
