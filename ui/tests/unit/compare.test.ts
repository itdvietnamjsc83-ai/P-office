/* L9: So sánh / Kết hợp tài liệu – chấp nhận hết = bản sửa, từ chối hết = bản gốc; giữ định dạng; kết hợp giữ tác giả */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { compareHtml, compareModels, type CmpOpts } from '../../src/apps/writer/compare';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { DEFAULT_SETUP_BASE } from '../../src/apps/writer/layout';

const opt = (o: Partial<CmpOpts> = {}): CmpOpts => ({ mode: 'compare', author: 'So sánh', time: '2026-12-17T10:00', level: 'word', cls: () => 'au-0', ...o });
const box = (h: string) => { const d = document.createElement('div'); d.innerHTML = h; return d; };
const view = (h: string, accept: boolean) => {
  const d = box(h);
  d.querySelectorAll(accept ? 'del.tc' : 'ins.tc').forEach((x) => x.remove());
  d.querySelectorAll(accept ? 'ins.tc' : 'del.tc').forEach((x) => x.replaceWith(...Array.from(x.childNodes)));
  return Array.from(d.children).map((c) => (c.textContent ?? '').replace(/\s+/g, ' ').trim()).filter(Boolean);
};
const paras = (h: string) => Array.from(box(h).children).map((c) => (c.textContent ?? '').replace(/\s+/g, ' ').trim()).filter(Boolean);

describe('So sánh tài liệu', () => {
  it('thêm/bớt từ trong đoạn, đoạn bị xóa, đoạn mới, đoạn không đổi', () => {
    const o = '<p>Hôm nay trời đẹp.</p><p>Đoạn sẽ bị xóa hoàn toàn.</p><p>Giữ nguyên.</p><p>Báo cáo quý một năm nay.</p>';
    const r = '<p>Hôm nay trời rất đẹp.</p><p>Giữ nguyên.</p><p>Báo cáo quý hai năm nay.</p><p>Đoạn mới thêm.</p>';
    const { html, stats } = compareHtml(o, r, opt());
    expect(view(html, true)).toEqual(paras(r));
    expect(view(html, false)).toEqual(paras(o));
    const d = box(html);
    expect(Array.from(d.querySelectorAll('ins.tc')).map((x) => x.textContent?.trim())).toEqual(['rất', 'hai', 'Đoạn mới thêm.']);
    expect(Array.from(d.querySelectorAll('del.tc')).map((x) => x.textContent?.trim())).toEqual(['Đoạn sẽ bị xóa hoàn toàn.', 'một']);
    expect(d.querySelector('ins.tc')!.getAttribute('data-author')).toBe('So sánh');
    expect(stats.ins).toBe(3); expect(stats.del).toBe(2);
  });
  it('chữ thêm mang định dạng của bản sửa; ảnh/phương trình là một khối', () => {
    const o = '<p>Một hai ba <span class="eq" data-lin="x^2"></span></p>';
    const r = '<p>Một <b>bốn</b> hai ba <span class="eq" data-lin="x^3"></span></p>';
    const { html } = compareHtml(o, r, opt());
    const d = box(html);
    expect(d.querySelector('ins.tc b')?.textContent).toBe('bốn');
    expect(d.querySelector('del.tc .eq')?.getAttribute('data-lin')).toBe('x^2');
    expect(d.querySelector('ins.tc .eq')?.getAttribute('data-lin')).toBe('x^3');
  });
  it('bảng cùng khung: so từng ô', () => {
    const o = '<table><tbody><tr><td><p>A1</p></td><td><p>Giá 100</p></td></tr></tbody></table>';
    const r = '<table><tbody><tr><td><p>A1</p></td><td><p>Giá 120</p></td></tr></tbody></table>';
    const d = box(compareHtml(o, r, opt()).html);
    expect(d.querySelectorAll('table').length).toBe(1);
    expect(d.querySelector('td:nth-child(2) del.tc')?.textContent).toBe('100');
    expect(d.querySelector('td:nth-child(2) ins.tc')?.textContent).toBe('120');
  });
  it('mức ký tự', () => {
    const d = box(compareHtml('<p>quyết định</p>', '<p>quyết đinh</p>', opt({ level: 'char' })).html);
    expect(d.querySelector('del.tc')?.textContent).toBe('ị');
    expect(d.querySelector('ins.tc')?.textContent).toBe('i');
  });
  it('thay đổi đã theo dõi trong bản sửa coi như đã chấp nhận (So sánh)', () => {
    const d = box(compareHtml('<p>Một hai</p>', '<p>Một <ins class="tc" data-author="An">ba</ins><del class="tc" data-author="An">hai</del></p>', opt()).html);
    expect(Array.from(d.querySelectorAll('[data-author]')).map((x) => x.getAttribute('data-author'))).toEqual(['So sánh', 'So sánh']);
  });
});

describe('Kết hợp tài liệu', () => {
  it('giữ thay đổi đã theo dõi của bản sửa đúng tác giả; phần khác chưa đánh dấu ghi nhãn người kết hợp', () => {
    const o = '<p>Kế hoạch cũ được duyệt.</p>';
    const r = '<p>Kế hoạch <ins class="tc" data-author="An">năm 2027</ins> <del class="tc" data-author="Bình">cũ</del> đã được duyệt.</p>';
    const d = box(compareHtml(o, r, opt({ mode: 'combine', author: 'Cường' })).html);
    const marks = Array.from(d.querySelectorAll('ins.tc, del.tc')).map((x) => `${x.tagName}:${x.getAttribute('data-author')}:${x.textContent?.trim()}`);
    expect(marks).toContain('INS:An:năm 2027');
    expect(marks).toContain('DEL:Bình:cũ');
    expect(marks).toContain('INS:Cường:đã');
  });
  it('bản gốc đã có thay đổi theo dõi: giữ nguyên', () => {
    const o = '<p>Một <ins class="tc" data-author="An">hai</ins> ba</p>';
    const d = box(compareHtml(o, '<p>Một hai ba bốn</p>', opt({ mode: 'combine' })).html);
    expect(d.querySelector('ins.tc[data-author="An"]')?.textContent).toBe('hai');
    expect(d.querySelector('ins.tc[data-author="So sánh"]')?.textContent?.trim()).toBe('bốn');
  });
});

const hf = { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } as const;
const model = (html: string, o: Partial<DocxModel> = {}): DocxModel => ({ html, setup: { ...DEFAULT_SETUP_BASE, diffFirst: false }, hf: { def: hf, first: hf, even: hf } as DocxModel['hf'], comments: [], footnotes: [], title: 'So sánh', ...o });

describe('So sánh cả tài liệu (compareModels) và DOCX', () => {
  it('chú thích cuối trang theo thứ tự mới, ghi chú của hai bản, đối tượng giữ nguyên đổi khóa', async () => {
    const O = model('<p>Mở đầu<sup class="fnref">1</sup> và <mark class="cmt" data-cid="c1">kết</mark> luận.</p><p><span class="kobj" data-kobj="k1">[đối tượng]</span></p>',
      { footnotes: ['Chú thích A'], comments: [{ id: 'c1', quote: 'kết', text: 'Ý gốc', resolved: false, author: 'An', time: '' }], objs: { k1: '<w:r><w:t>X</w:t></w:r>' } });
    const R = model('<p>Mở đầu<sup class="fnref">1</sup> mới<sup class="fnref">2</sup> và <mark class="cmt" data-cid="c1">kết</mark> luận.</p><p><span class="kobj" data-kobj="k1">[đối tượng]</span> <span class="kobj" data-kobj="k2">[khác]</span></p>',
      { footnotes: ['Chú thích A', 'Chú thích B'], comments: [{ id: 'c1', quote: 'kết', text: 'Ý của bản sửa', resolved: false, author: 'Bình', time: '' }], objs: { k1: '<w:r><w:t>X</w:t></w:r>', k2: '<w:r><w:t>Y</w:t></w:r>' } });
    const { model: m, stats } = compareModels(O, R, opt());
    expect(stats.ins).toBeGreaterThan(0);
    expect(m.footnotes).toEqual(['Chú thích A', 'Chú thích B']);
    const d = box(m.html);
    expect(Array.from(d.querySelectorAll('sup.fnref')).map((x) => x.textContent)).toEqual(['1', '2']);
    expect(d.querySelector('ins.tc sup.fnref')?.textContent).toBe('2');
    expect(d.querySelector('ins.tc [data-kobj]')?.getAttribute('data-kobj')).toBe('r~k2');
    expect(m.objs!['r~k2']).toContain('Y');
    expect(m.comments.map((c) => c.id)).toContain('c1');
    // ghi DOCX: thay đổi thành w:ins/w:del, đọc lại vẫn là ins.tc/del.tc
    const bytes = await writeDocx(m);
    const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
    expect(xml).toMatch(/<w:ins [^>]*w:author="So sánh"/);
    const f = await readDocx(bytes);
    expect(box(f.html).querySelectorAll('ins.tc').length).toBeGreaterThan(0);
    expect(f.footnotes.length).toBe(2);
  });
  it('xóa đoạn và từ: ghi w:del với w:delText', async () => {
    const { model: m, stats } = compareModels(model('<p>Một hai ba.</p><p>Bỏ đoạn này.</p>'), model('<p>Một ba.</p>'), opt({ author: 'Kiểm tra' }));
    expect(stats.del).toBe(2);
    const xml = await (await JSZip.loadAsync(await writeDocx(m))).file('word/document.xml')!.async('string');
    expect(xml).toMatch(/<w:del [^>]*w:author="Kiểm tra"/);
    expect(xml).toContain('<w:delText');
  });
});
