/* Đợt 5 – bộ 30+ tệp tương thích: với MỖI tệp trong tests/fixtures/compat (openpyxl / python-docx / python-pptx /
   LibreOffice lưu lại) → P.Office mở (không ném lỗi) → lưu lại → mở lại bằng P.Office, bằng thư viện Python
   (so sánh nội dung với tệp gốc) và bằng LibreOffice (chuyển sang PDF). Tệp sinh bằng tests/fixtures/compat/make_compat.py. */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync, readdirSync, existsSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join, basename } from 'node:path';
import { readXlsx, writeXlsx } from '../../src/apps/sheet/xlsx';
import { getValue, type Book } from '../../src/apps/formula';
import type { SheetData } from '../../src/apps/sheet/model';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import { readPptx } from '../../src/apps/slide/pptx-read';
import { writePptx } from '../../src/apps/slide/pptx-write';

const FIX = join(__dirname, '..', 'fixtures', 'compat');
const OUT = join(__dirname, '..', 'out', 'compat');
mkdirSync(OUT, { recursive: true });
const PY = (script: string, file: string) => JSON.parse(execFileSync('python3', ['-I', join(FIX, script), file], { maxBuffer: 64 << 20 }).toString());
const toBuf = (u: Uint8Array) => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
const bookApi = (book: SheetData[], names: Record<string, string>): Book => ({ names: book.map((s) => s.name), raw: (i, a) => book[i]?.cells[a]?.v ?? '', defs: names, cached: (i, a) => book[i]?.cells[a]?.cv });
const cellValue = (book: SheetData[], names: Record<string, string>) => (i: number, a: string) => { try { return getValue(bookApi(book, names), i, a) as string | number | boolean; } catch (e) { return { err: (e as Error).message }; } };
/** LibreOffice mở được tệp lưu lại và xuất PDF ≥ 1 trang */
const loPdf = (file: string) => {
  execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', OUT, file], { stdio: 'ignore', timeout: 180000 });
  const pdf = join(OUT, basename(file).replace(/\.\w+$/, '.pdf'));
  const info = execFileSync('pdfinfo', [pdf]).toString();
  return Number(/Pages:\s+(\d+)/.exec(info)?.[1] ?? 0);
};
type Cells = Record<string, string>;
const files = existsSync(FIX) ? readdirSync(FIX).filter((f) => /\.(xlsx|docx|pptx)$/.test(f)).sort() : [];
const summary: string[] = [];

describe('Bộ tệp tương thích (mở – lưu – mở lại)', () => {
  it('có ít nhất 30 tệp mẫu', () => { expect(files.length).toBeGreaterThanOrEqual(30); });

  for (const name of files.filter((f) => f.endsWith('.xlsx'))) {
    it(`XLSX ${name}`, async () => {
      const src = join(FIX, name);
      const f = await readXlsx(toBuf(new Uint8Array(readFileSync(src))));
      expect(f.book.length).toBeGreaterThan(0);
      const bytes = await writeXlsx(f.book, { names: f.names, active: f.active, keep: f.keep, cellValue: cellValue(f.book, f.names) });
      const dst = join(OUT, name); writeFileSync(dst, bytes);
      const again = await readXlsx(toBuf(bytes)); // P.Office mở lại được
      expect(again.book.map((s) => s.name)).toEqual(f.book.map((s) => s.name));
      const a = PY('compat_inspect.py', src), b = PY('compat_inspect.py', dst);
      const diffs: string[] = [];
      expect(b.sheets.map((s: { name: string }) => s.name)).toEqual(a.sheets.map((s: { name: string }) => s.name));
      a.sheets.forEach((sa: { name: string; state: string; cells: Cells; merged: string[]; images: number; charts: number; freeze: string | null; hiddenRows: number[]; hiddenCols: string[]; tables: string[]; cf: number; dv: number; protected: boolean; printArea: string | null }, i: number) => {
        const sb = b.sheets[i];
        for (const [addr, v] of Object.entries(sa.cells)) {
          const w = sb.cells[addr];
          if (w === v) continue;
          // số: so sánh gần đúng; công thức: bỏ khoảng trắng; ngày giờ: openpyxl trả cùng kiểu nếu định dạng số còn
          if (v.startsWith('N:') && w?.startsWith('N:') && Math.abs(Number(v.slice(2)) - Number(w.slice(2))) < 1e-6) continue;
          if (v.startsWith('F:') && w?.startsWith('F:') && v.replace(/\s/g, '') === w.replace(/\s/g, '')) continue;
          diffs.push(`${sa.name}!${addr}: ${v} → ${w}`);
        }
        for (const k of ['state', 'merged', 'images', 'charts', 'freeze', 'hiddenRows', 'hiddenCols', 'tables', 'cf', 'dv', 'protected', 'printArea', 'orientation'] as const) {
          const va = (sa as Record<string, unknown>)[k] ?? (k === 'orientation' ? 'portrait' : null), vb = sb[k] ?? (k === 'orientation' ? 'portrait' : null); // không có pageSetup = dọc
          if (JSON.stringify(va) !== JSON.stringify(vb)) diffs.push(`${sa.name}.${k}: ${JSON.stringify(va)} → ${JSON.stringify(vb)}`);
        }
      });
      if (JSON.stringify(a.names) !== JSON.stringify(b.names)) diffs.push(`names: ${a.names} → ${b.names}`);
      expect(diffs.slice(0, 12)).toEqual([]);
      const pages = loPdf(dst); expect(pages).toBeGreaterThan(0);
      summary.push(`${name}: ${a.sheets.length} trang tính, ${a.sheets.reduce((n: number, s: { cells: Cells }) => n + Object.keys(s.cells).length, 0)} ô, PDF ${pages} trang, chưa hỗ trợ: ${f.unsupported.join('; ') || 'không'}`);
    }, 180000);
  }

  for (const name of files.filter((f) => f.endsWith('.docx'))) {
    it(`DOCX ${name}`, async () => {
      const src = join(FIX, name);
      const f = await readDocx(readFileSync(src));
      expect(f.html.length).toBeGreaterThan(0);
      const bytes = await writeDocx(f);
      const dst = join(OUT, name); writeFileSync(dst, bytes);
      const again = await readDocx(bytes); expect(again.html.length).toBeGreaterThan(0);
      const a = PY('compat_inspect.py', src), b = PY('compat_inspect.py', dst);
      const diffs: string[] = [];
      const norm = (s: string) => s.replace(/\s+/g, ' ').trim();
      const pa: string[] = a.paras.map(norm), pb: string[] = b.paras.map(norm);
      // mọi đoạn có chữ của tệp gốc phải còn (theo đúng thứ tự) trong tệp lưu lại
      let j = 0; for (const t of pa) { const k = pb.indexOf(t, j); if (k < 0) diffs.push(`thiếu đoạn: ${t.slice(0, 60)}`); else j = k + 1; }
      if (a.tables.length !== b.tables.length) diffs.push(`bảng: ${a.tables.length} → ${b.tables.length}`);
      a.tables.forEach((t: string[][], i: number) => { const u = b.tables[i]; if (!u) return; if (JSON.stringify(t.map((r) => r.map(norm))) !== JSON.stringify(u.map((r: string[]) => r.map(norm)))) diffs.push(`bảng ${i + 1} khác nội dung`); });
      for (const k of ['images', 'sections', 'comments', 'headers', 'orient'] as const) if (JSON.stringify(a[k]) !== JSON.stringify(b[k])) diffs.push(`${k}: ${JSON.stringify(a[k])} → ${JSON.stringify(b[k])}`);
      expect(diffs.slice(0, 12)).toEqual([]);
      const pages = loPdf(dst); expect(pages).toBeGreaterThan(0);
      summary.push(`${name}: ${pa.length} đoạn, ${a.tables.length} bảng, ${a.images} ảnh, PDF ${pages} trang, chưa hỗ trợ: ${f.unsupported.join('; ') || 'không'}`);
    }, 180000);
  }

  for (const name of files.filter((f) => f.endsWith('.pptx'))) {
    it(`PPTX ${name}`, async () => {
      const src = join(FIX, name);
      const f = await readPptx(readFileSync(src));
      expect(f.slides.length).toBeGreaterThan(0);
      const bytes = await writePptx(f);
      const dst = join(OUT, name); writeFileSync(dst, bytes);
      const again = await readPptx(bytes); expect(again.slides.length).toBe(f.slides.length);
      const a = PY('compat_inspect.py', src), b = PY('compat_inspect.py', dst);
      const diffs: string[] = [];
      if (a.slides.length !== b.slides.length) diffs.push(`số trang: ${a.slides.length} → ${b.slides.length}`);
      if (a.w !== b.w || a.h !== b.h) diffs.push(`kích thước: ${a.w}×${a.h} → ${b.w}×${b.h}`);
      const norm = (s: string) => s.replace(/\s+/g, ' ').trim();
      a.slides.forEach((sa: { texts: string[]; pics: number; charts: number; tables: number; notes: string; hidden: boolean }, i: number) => {
        const sb = b.slides[i]; if (!sb) return;
        const tb = sb.texts.map(norm);
        for (const t of sa.texts.map(norm)) if (!tb.includes(t)) diffs.push(`trang ${i + 1} thiếu chữ: ${t.slice(0, 50)}`);
        for (const k of ['pics', 'charts', 'tables', 'hidden'] as const) if (sa[k] !== sb[k]) diffs.push(`trang ${i + 1}.${k}: ${sa[k]} → ${sb[k]}`);
        if (norm(sa.notes) !== norm(sb.notes)) diffs.push(`trang ${i + 1} ghi chú khác`);
      });
      expect(diffs.slice(0, 12)).toEqual([]);
      const pages = loPdf(dst); expect(pages).toBe(a.slides.filter((s: { hidden: boolean }) => !s.hidden).length || a.slides.length);
      summary.push(`${name}: ${a.slides.length} trang, PDF ${pages} trang, chưa hỗ trợ: ${f.unsupported.join('; ') || 'không'}`);
    }, 180000);
  }

  it('ghi tóm tắt', () => { writeFileSync(join(OUT, 'compat-summary.md'), ['# Bộ tệp tương thích – kết quả', '', ...summary.map((s) => '- ' + s)].join('\n')); });
});
