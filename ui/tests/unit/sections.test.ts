/* Đầu/chân trang + số trang theo section (góp ý chạy thử 1.0.0):
   - liên kết từng ô với section trước, số trang tiếp nối/bắt đầu lại;
   - ghi DOCX: phần giống section trước không ghi (Word tự liên kết), phần khác ghi riêng, pgNumType từng section;
   - mở tệp Word nhiều section → lưu lại không sửa: giữ nguyên tham chiếu đầu/chân trang gốc (kể cả logo). */
import { describe, it, expect } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel, HF, HFAll } from '../../src/apps/writer/docx-common';
import { DEFAULT_SETUP_BASE } from '../../src/apps/writer/layout';
import { buildSecs, effHF, linkAll, linkNone, pageNumbers, srcOf, type SecData } from '../../src/apps/writer/sections';

const H = (hdr: [string, string, string], ftr: [string, string, string] = ['', '', '']): HF => ({ hdr, ftr, hs: 'plain', fs: 'plain' });
const ALL = (h: HF): HFAll => ({ def: h, first: JSON.parse(JSON.stringify(h)), even: JSON.parse(JSON.stringify(h)) });
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
const brk = (d: SecData) => `<div class="brk" data-brk="sec-next" contenteditable="false" data-hf="${esc(JSON.stringify(d))}"><span>Ngắt section</span></div>`;
const docXml = async (b: Uint8Array) => (await (await JSZip.loadAsync(b)).file('word/document.xml')!.async('string'));
const sects = (xml: string) => Array.from(xml.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g), (m) => m[0]);

describe('Section: liên kết và số trang', () => {
  const setup = { ...DEFAULT_SETUP_BASE, m: { ...DEFAULT_SETUP_BASE.m } };
  const s0: SecData = { hf: ALL(H(['Cơ quan', '', 'Mật'])), link: linkNone(), pn: { restart: true, start: 1, fmt: '1' }, first: false };
  const s1: SecData = { hf: ALL(H(['', '', 'Phụ lục'])), link: { hdr: [true, true, false], ftr: [true, true, true] }, pn: { restart: true, start: 1, fmt: 'I' }, first: false };
  it('ô liên kết lấy nội dung section trước, ô riêng giữ nội dung riêng', () => {
    const secs = buildSecs([s0, s1], ALL(H(['x', 'y', 'z'])), { ...setup, hfLink: linkAll() });
    expect(effHF(secs, 1).def.hdr).toEqual(['Cơ quan', '', 'Phụ lục']);
    expect(effHF(secs, 2).def.hdr).toEqual(['Cơ quan', '', 'Phụ lục']); // section cuối liên kết toàn bộ → giống section 2
    expect(srcOf(secs, 2, 'hdr', 0)).toBe(0);
    expect(srcOf(secs, 2, 'hdr', 2)).toBe(1);
  });
  it('số trang: tiếp nối hoặc bắt đầu lại theo section, kiểu số riêng', () => {
    const secs = buildSecs([s0, s1], ALL(H(['', '', ''])), { ...setup, start: 5, hfLink: linkAll(), pnLast: { restart: false, start: 1, fmt: '1' } });
    const pages = [{ sec: 0, first: true }, { sec: 0, first: false }, { sec: 1, first: true }, { sec: 1, first: false }, { sec: 2, first: true }];
    expect(pageNumbers(pages, secs).map((p) => `${p.n}${p.fmt}`)).toEqual(['51', '61', '1I', '2I', '31']);
  });
});

describe('Section: ghi và đọc DOCX', () => {
  const setup = { ...DEFAULT_SETUP_BASE, m: { ...DEFAULT_SETUP_BASE.m } };
  const model = (html: string, hf: HFAll, extra: Partial<typeof setup> = {}): DocxModel => ({ html, setup: { ...setup, ...extra }, hf, comments: [], footnotes: [] });

  it('tài liệu mới 3 section: section giữa không ghi tham chiếu (liên kết), section cuối có đầu trang riêng + pgNumType', async () => {
    const d0: SecData = { hf: ALL(H(['Công ty ABC', '', ''], ['', 'Trang {PAGE}', ''])), link: linkNone(), pn: { restart: true, start: 1, fmt: '1' }, first: false };
    const d1: SecData = { hf: ALL(H(['', '', ''])), link: linkAll(), pn: { restart: false, start: 1, fmt: '1' }, first: false };
    const html = `<p>A</p>${brk(d0)}<p>B</p>${brk(d1)}<p>C</p>`;
    const last = ALL(H(['', '', 'PHỤ LỤC'], ['', '', '']));
    const bytes = await writeDocx(model(html, last, { hfLink: { hdr: [true, true, false], ftr: [true, true, true] }, pnLast: { restart: true, start: 1, fmt: 'I' } }));
    const ss = sects(await docXml(bytes));
    expect(ss).toHaveLength(3);
    expect(ss[0]).toMatch(/headerReference w:type="default"/);
    expect(ss[0]).toMatch(/footerReference w:type="default"/);
    expect(ss[1]).not.toMatch(/headerReference|footerReference/); // giống hệt section trước → Word tự "Liên kết với trước"
    expect(ss[2]).toMatch(/headerReference w:type="default"/);
    expect(ss[2]).not.toMatch(/footerReference/); // chân trang vẫn liên kết
    expect(ss[2]).toMatch(/<w:pgNumType w:fmt="upperRoman" w:start="1"\/>/);
    expect(ss[1]).toMatch(/<w:pgNumType w:fmt="decimal"\/>/);
    // đọc lại: liên kết suy ra từ nội dung, ô riêng giữ nguyên
    const f = await readDocx(bytes);
    expect(f.hf.def.hdr).toEqual(['Công ty ABC', '', 'PHỤ LỤC']);
    expect(f.setup.hfLink).toEqual({ hdr: [true, true, false], ftr: [true, true, true] });
    expect(f.setup.pnLast).toEqual({ restart: true, start: 1, fmt: 'I' });
    const datas = Array.from(f.html.matchAll(/data-hf="([^"]+)"/g), (m) => JSON.parse(m[1].replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&amp;/g, '&')) as SecData);
    expect(datas).toHaveLength(2);
    expect(datas[1].link.hdr).toEqual([true, true, true]);
    expect(datas[0].hf.def.ftr[1]).toBe('Trang {PAGE}');
    // lưu lại không sửa gì: sectPr giữ nguyên từng byte
    const again = sects(await docXml(await writeDocx({ ...f })));
    const norm = (x: string) => x.replace(/\s*xmlns:\w+="[^"]*"/g, '').replace(/\w+:id=/g, 'r:id=');
    expect(again.map(norm)).toEqual(sects(await docXml(bytes)).map(norm)); // cùng nội dung (tham chiếu, pgNumType…)
  });

  it('tệp mẫu 2 section: lưu lại không sửa → giữ tham chiếu đầu/chân trang gốc, không sinh phần mới', async () => {
    const orig = readFileSync(join(__dirname, '..', 'fixtures', 'sample1.docx'));
    const f = await readDocx(orig);
    const out = await writeDocx({ ...f });
    const zip = await JSZip.loadAsync(out);
    expect(Object.keys(zip.files).filter((p) => /header_po|footer_po/.test(p))).toEqual([]);
    const a = sects(await docXml(new Uint8Array(orig))).map((x) => x.match(/<w:(header|footer)Reference[^>]*>/g)?.join('') ?? '');
    const b = sects(await docXml(out)).map((x) => x.match(/<w:(header|footer)Reference[^>]*>/g)?.join('') ?? '');
    expect(b.map((x) => x.replace(/\s*xmlns:\w+="[^"]*"/g, '').replace(/\w+:id=/g, 'r:id='))).toEqual(a.map((x) => x.replace(/\s*xmlns:\w+="[^"]*"/g, '').replace(/\w+:id=/g, 'r:id=')));
  });

  // tệp Word thật người dùng gửi (nếu có trên máy làm việc)
  const REAL = ['/mnt/project-files/uploads/hearth/401b7b16-cd04-41f2-9b21-86a333dbad0f', '/mnt/project-files/uploads/hearth/8058528e-8aeb-46b2-a9e7-ad51e7478b8f'].filter((p) => existsSync(p));
  it.skipIf(!REAL.length)('tệp Word thật: mở – lưu không sửa giữ nguyên đầu/chân trang của mọi section', async () => {
    for (const p of REAL) {
      const orig = readFileSync(p);
      const f = await readDocx(orig);
      const out = await writeDocx({ ...f });
      const refs = (x: string) => sects(x).map((s) => (s.match(/<w:(header|footer)Reference[^>]*>/g) ?? []).map((r) => r.replace(/\s*xmlns:\w+="[^"]*"/g, '').replace(/\w+:id=/, 'r:id=')).join(''));
      expect(refs(await docXml(out))).toEqual(refs(await docXml(new Uint8Array(orig))));
      const zip = await JSZip.loadAsync(out);
      expect(Object.keys(zip.files).filter((q) => /header_po|footer_po/.test(q))).toEqual([]);
    }
  });
});

describe('Thiết kế đầu/chân trang tự do: chữ định dạng, nhiều dòng, logo', () => {
  const setup = { ...DEFAULT_SETUP_BASE, m: { ...DEFAULT_SETUP_BASE.m } };
  it('ghi DOCX thành bảng 3 cột (ảnh có quan hệ riêng của phần đầu trang) và đọc lại giữ định dạng', async () => {
    const png = 'data:image/png;base64,' + readFileSync(join(__dirname, '..', 'fixtures', 'dot.png')).toString('base64');
    const left = `<img src="${png}" style="height:40px">`;
    const mid = '<span style="font-weight:bold;color:#C00000">CÔNG TY A &amp; B</span><br><span style="font-style:italic">Phòng Kỹ thuật</span>';
    const hf: HF = { hdr: [left, mid, 'Số: 12/BC'], ftr: ['', 'Trang {PAGE}/{PAGES}', ''], hs: 'band', fs: 'line' };
    const bytes = await writeDocx({ html: '<p>Nội dung</p>', setup, hf: ALL(hf), comments: [], footnotes: [] });
    const zip = await JSZip.loadAsync(bytes);
    const hdrName = Object.keys(zip.files).find((p) => /^word\/header[^/]*\.xml$/.test(p))!;
    const hx = await zip.file(hdrName)!.async('string');
    expect(hx).toMatch(/<w:tbl>/);
    expect(hx).toMatch(/<w:b\/>/);
    expect(hx).toMatch(/<w:color w:val="C00000"\/>/);
    expect(hx).toMatch(/<w:shd [^>]*w:fill=/); // dải màu
    expect(hx).toMatch(/a:blip r:embed="(rId\d+)"/);
    const rels = await zip.file(hdrName.replace('word/', 'word/_rels/') + '.rels')!.async('string');
    expect(rels).toMatch(/relationships\/image/);
    const f = await readDocx(bytes);
    expect(f.hf.def.hdr[0]).toMatch(/^<img src="data:image\/png;base64,/);
    expect(f.hf.def.hdr[1]).toContain('font-weight:bold');
    expect(f.hf.def.hdr[1]).toContain('color:#C00000');
    expect(f.hf.def.hdr[1]).toContain('CÔNG TY A &amp; B');
    expect(f.hf.def.hdr[1]).toContain('<br>');
    expect(f.hf.def.hdr[1]).toContain('Phòng Kỹ thuật');
    expect(f.hf.def.hdr[2].replace(/<span class="nbs">([^<]*)<\/span>/g, '$1')).toBe('Số: 12/BC'); // .nbs: khung không ngắt sau "/" (chỉ để hiển thị)
    expect(f.hf.def.hs).toBe('band');
    expect(f.hf.def.ftr[1]).toBe('Trang {PAGE}/{PAGES}');
    expect(f.hf.def.fs).toBe('line');
  });
});
