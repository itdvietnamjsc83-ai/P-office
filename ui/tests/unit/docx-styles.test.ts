/* Kiểu (Style) như Word: kiểu đoạn, ký tự, liên kết, đánh số theo kiểu, viền/nền, tab, kiểu dựng sẵn đã sửa – ghi DOCX và đọc lại */
import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { DEFAULT_SETUP_BASE } from '../../src/apps/writer/layout';
import { allStyles, applyStyle, changedKeys, effective, makeStyleId, numSample, stampStyleNums, styleCss, styleOfEl, type StyleDef } from '../../src/apps/writer/styles';
import { HEAD_NUMS, extendSpec, headNumbers, headNumCss } from '../../src/apps/writer/textfmt';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const hf = { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } as const;

const STYLES: StyleDef[] = [
  { id: 'Trichyeu', name: 'Trích yếu', type: 'para', base: 'Normal', next: 'Normal', quick: true, mod: true, auto: true,
    font: { size: 14, bold: true, color: '#1f4e79' }, para: { align: 'center', left: 1, first: 0, before: 6, after: 12, ls: 1.5, keepNext: true, tabs: [{ pos: 8, align: 'center', leader: 'none' }, { pos: 16, align: 'right', leader: 'dots' }], border: { sides: 'bottom', style: 'double', width: 1.5, color: '#c00000' }, shade: '#fff2cc' } },
  { id: 'Nhanmanh', name: 'Nhấn mạnh', type: 'char', quick: true, mod: true, font: { italic: true, color: '#c00000', smallCaps: true }, para: {} },
  { id: 'Dieu', name: 'Điều', type: 'para', base: 'Normal', quick: true, mod: true, font: { bold: true }, para: { left: 1.5, first: -1.5, num: { kind: 'number', fmt: 'decimal', before: 'Điều ', after: '.', start: 1 } } },
  { id: 'Gach', name: 'Gạch đầu dòng', type: 'linked', base: 'Normal', quick: false, mod: true, font: { size: 12 }, para: { left: 0.63, first: -0.63, num: { kind: 'bullet', sym: '+' } }, lang: 'none' },
  { id: 'Heading1', name: 'Heading 1', builtin: true, mod: true, font: { size: 18, color: '#ff0000' }, para: { before: 18 } },
];

describe('Kiểu (Style)', () => {
  it('logic: gộp theo Dựa trên, CSS, đổi thuộc tính, mã kiểu, chữ mẫu đánh số', () => {
    const all = allStyles([...STYLES, { id: 'Con', name: 'Con', base: 'Trichyeu', font: { size: undefined, italic: true }, para: { left: undefined } }]);
    const e = effective('Con', all)!;
    expect(e.font.size).toBe(14); // undefined = theo kiểu gốc
    expect(e.font.italic).toBe(true);
    expect(e.para.left).toBe(1);
    const css = styleCss(STYLES);
    expect(css).toMatch(/\[data-ps="Trichyeu"\]\{[^}]*font-size:14pt/);
    expect(css).toMatch(/\[data-cs="Nhanmanh"\]\{[^}]*font-style:italic/);
    expect(css).toMatch(/h1:not\(\.title\):not\(\[data-ps\]\)\{[^}]*font-size:18pt/);
    // kiểu tự tạo có đánh số: số tính sẵn theo thứ tự trong tài liệu (data-sn) kèm các cấp con (data-nlvl) như danh sách nhiều cấp của Word
    expect(css).toMatch(/\[data-ps="Dieu"\]:not\(li,\[data-nonum\],\[data-snx\]\)\[data-sn\]::before\{content:attr\(data-sn\)/);
    expect(css).toMatch(/\[data-ps="Dieu"\]\[data-nlvl="1"\]\{margin-left:2.13cm;text-indent:-1.5cm\}/);
    expect(css).toMatch(/body,\.po-print-doc\{counter-reset:[^}]*ps-Gach 0/);
    {
      const d2 = new DOMParser().parseFromString('<div class="ed"><p data-ps="Dieu">a</p><p data-ps="Dieu" data-nlvl="1">b</p><p data-ps="Dieu" data-nlvl="1">c</p><p data-ps="Dieu" data-nlvl="2">d</p><p data-ps="Dieu">e</p><p data-ps="Dieu" data-nlvl="1">f</p></div>', 'text/html');
      const root = d2.querySelector('.ed') as HTMLElement;
      stampStyleNums(root, allStyles(STYLES));
      expect(Array.from(root.querySelectorAll('p'), (x) => x.dataset.sn).join(' ')).toBe('Điều 1. a. b. i. Điều 2. a.');
      const c = { ...STYLES[2], para: { ...STYLES[2].para, num: { ...STYLES[2].para.num!, lv: [undefined, { fmt: 'decimal', start: 1, text: '%1.%2.' }] } } };
      stampStyleNums(root, allStyles([STYLES[0], STYLES[1], c, ...STYLES.slice(3)]));
      expect(Array.from(root.querySelectorAll('p'), (x) => x.dataset.sn).join(' ')).toBe('Điều 1. 1.1. 1.2. i. Điều 2. 2.1.');
    }
    expect(numSample(STYLES[2].para.num!, 3)).toBe('Điều 3.');
    expect(changedKeys(STYLES[0], { ...STYLES[0], font: { ...STYLES[0].font, size: 16 } })).toEqual(['size']);
    expect(makeStyleId('Trích yếu', all)).toBe('Trichyeu2');
    const d = new DOMParser().parseFromString('<div class="ed"><p style="margin-left:2cm;font-size:20pt">x</p></div>', 'text/html');
    const [h] = applyStyle([d.querySelector('p')!], 'Heading1', all);
    expect(h.tagName).toBe('H1');
    expect(h.getAttribute('style')).toBeNull(); // áp kiểu: bỏ định dạng đoạn trực tiếp như Word
  });

  it('ghi DOCX: styles.xml đúng lược đồ, Word/python-docx đọc được; P.Office đọc lại giữ kiểu', async () => {
    const m: DocxModel = {
      html: `<h1>Đề mục</h1><p data-ps="Trichyeu">Trích yếu văn bản</p><p>Câu có <span data-cs="Nhanmanh">chữ nhấn mạnh</span> ở giữa.</p>
<p data-ps="Dieu">Phạm vi điều chỉnh</p><p data-ps="Dieu">Đối tượng áp dụng</p><p data-ps="Gach">Ý thứ nhất có <span data-cs="Gach">phần chữ</span></p>`,
      setup: { ...DEFAULT_SETUP_BASE, diffFirst: false }, hf: { def: hf, first: hf, even: hf } as DocxModel['hf'], comments: [], footnotes: [], title: 'Kiểu',
      styles: STYLES,
    };
    const bytes = await writeDocx(m);
    const p = join(OUT, 'styles.docx');
    writeFileSync(p, bytes);
    const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, docx
d = docx.Document(sys.argv[1])
st = {s.style_id: s for s in d.styles}
def info(i):
    s = st[i]
    return {'name': s.name, 'type': int(s.type), 'base': s.base_style.style_id if s.base_style is not None else None,
            'size': s.font.size.pt if s.font.size else None, 'bold': s.font.bold, 'italic': s.font.italic}
out = {k: info(k) for k in ['Trichyeu', 'Nhanmanh', 'Dieu', 'Gach', 'GachChar', 'Heading1']}
out['paras'] = [(p.style.style_id, p.text) for p in d.paragraphs]
out['runs'] = [(r.style.style_id if r.style is not None else None, r.text) for p in d.paragraphs for r in p.runs if r.text.strip()]
import zipfile, re
x = zipfile.ZipFile(sys.argv[1]).read('word/styles.xml').decode()
out['tri'] = re.search(r'<w:style[^>]*w:styleId="Trichyeu".*?</w:style>', x, re.S).group(0)
out['dieu'] = re.search(r'<w:style[^>]*w:styleId="Dieu".*?</w:style>', x, re.S).group(0)
n = zipfile.ZipFile(sys.argv[1]).read('word/numbering.xml').decode()
out['lvlText'] = re.findall(r'<w:lvlText w:val="([^"]*)"', n)
print(json.dumps(out, ensure_ascii=False))`, p]).toString());
    expect(j.Trichyeu).toMatchObject({ name: 'Trích yếu', type: 1, base: 'Normal', size: 14, bold: true });
    expect(j.Nhanmanh).toMatchObject({ name: 'Nhấn mạnh', type: 2, italic: true });
    expect(j.Heading1.size).toBe(18);
    expect(j.Heading1.bold).toBe(true); // kiểu dựng sẵn: chỉ vá phần đã sửa, giữ đậm
    expect(j.GachChar.type).toBe(2);
    // thứ tự phần tử trong pPr theo lược đồ: keepNext, pBdr, shd, tabs, spacing, ind, jc
    const order = ['keepNext', 'pBdr', 'shd', 'tabs', 'spacing', 'ind', 'jc'].map((k) => j.tri.indexOf('<w:' + k));
    expect(order.every((v: number, i: number) => v > 0 && (i === 0 || v > order[i - 1]))).toBe(true);
    expect(j.tri).toMatch(/<w:autoRedefine\/>/);
    expect(j.dieu).toMatch(/<w:numPr><w:ilvl w:val="0"\/><w:numId w:val="\d+"\/><\/w:numPr>/);
    expect(j.lvlText).toEqual(expect.arrayContaining(['Điều %1.', '+']));
    expect(j.paras.map((x: [string, string]) => x[0])).toEqual(['Heading1', 'Trichyeu', 'Normal', 'Dieu', 'Dieu', 'Gach']);
    expect(j.runs).toEqual(expect.arrayContaining([['Nhanmanh', 'chữ nhấn mạnh'], ['GachChar', 'phần chữ']]));

    // P.Office đọc lại
    const d = await readDocx(bytes);
    const byId = new Map((d.styles ?? []).map((s) => [s.id, s]));
    expect(byId.get('Trichyeu')).toMatchObject({ name: 'Trích yếu', type: 'para', font: { size: 14, bold: true }, para: { align: 'center', left: 1, before: 6, after: 12, ls: 1.5, keepNext: true }, auto: true });
    expect(byId.get('Trichyeu')!.para.border).toMatchObject({ sides: 'bottom', style: 'double', color: '#c00000' });
    expect(byId.get('Trichyeu')!.para.shade?.toLowerCase()).toBe('#fff2cc');
    expect(byId.get('Trichyeu')!.para.tabs).toEqual([{ pos: 8, align: 'center', leader: 'none' }, { pos: 16, align: 'right', leader: 'dots' }]);
    expect(byId.get('Nhanmanh')).toMatchObject({ type: 'char', font: { italic: true, color: '#C00000' } });
    expect(byId.get('Dieu')!.para.num).toMatchObject({ kind: 'number', fmt: 'decimal', before: 'Điều ', after: '.' });
    expect(byId.get('Gach')).toMatchObject({ type: 'linked' });
    expect(byId.get('Gach')!.para.num).toMatchObject({ kind: 'bullet', sym: '+' });
    // đánh số theo kiểu không bị đổi thành danh sách
    expect(d.html).not.toMatch(/<ol|<ul/);
    expect((d.html.match(/data-ps="Dieu"/g) ?? []).length).toBe(2);
    expect(d.html).toMatch(/<span data-cs="Nhanmanh">[^<]*chữ nhấn mạnh/);
    expect(d.html).toMatch(/<span data-cs="Gach">[^<]*phần chữ/);
  });

  it('Heading 4–9 và đề mục tự tạo: đánh số 9 cấp, ghi DOCX (kiểu Heading N, numPr), đọc lại giữ cấp', async () => {
    const spec = HEAD_NUMS.find((h) => h.id === 'roman-dec')!;
    expect(extendSpec(spec).lv).toHaveLength(9);
    expect(headNumbers([1, 2, 3, 4, 5, 4, 2, 3, 4], spec)).toEqual(['I.', 'I.1.', 'I.1.1.', 'I.1.1.1.', 'I.1.1.1.1.', 'I.1.1.2.', 'I.2.', 'I.2.1.', 'I.2.1.1.']);
    expect(headNumCss(spec)).toMatch(/\[data-outline="9"\]:not\(\[data-olp\]\)\)\[data-hn\][^{]*::before/);
    const all = allStyles([{ id: 'DeMucX', name: 'Đề mục X', base: 'Normal', font: { bold: true }, para: { outline: 4 }, mod: true }]);
    const d0 = new DOMParser().parseFromString('<div class="ed"><p>a</p><p>b</p></div>', 'text/html');
    const [a, b] = Array.from(d0.querySelectorAll('p'));
    applyStyle([a], 'Heading6', all); applyStyle([b], 'DeMucX', all);
    expect(a.dataset.outline).toBe('6'); expect(styleOfEl(a)).toBe('Heading6');
    expect(b.dataset.outline).toBe('4'); expect(styleOfEl(b)).toBe('DeMucX');
    const m: DocxModel = {
      html: '<h1>Một</h1><h2>Hai</h2><h3>Ba</h3><p data-outline="4">Bốn</p><p data-outline="5">Năm</p><p data-ps="DeMucX" data-outline="4">Bốn tự tạo</p>',
      setup: { ...DEFAULT_SETUP_BASE, diffFirst: false }, hf: { def: hf, first: hf, even: hf } as DocxModel['hf'], comments: [], footnotes: [], title: 'Đề mục',
      headNum: spec, styles: [{ id: 'DeMucX', name: 'Đề mục X', type: 'para', base: 'Normal', font: { bold: true }, para: { outline: 4 }, mod: true, quick: true }],
    };
    const bytes = await writeDocx(m);
    const p = join(OUT, 'headings9.docx');
    writeFileSync(p, bytes);
    const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile, re, docx
d = docx.Document(sys.argv[1])
x = zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode()
print(json.dumps({'styles': [p.style.style_id for p in d.paragraphs], 'ilvl': re.findall(r'<w:ilvl w:val="(\\d)"/>', x)}))`, p]).toString());
    expect(j.styles).toEqual(['Heading1', 'Heading2', 'Heading3', 'Heading4', 'Heading5', 'DeMucX']);
    expect(j.ilvl).toEqual(['0', '1', '2', '3', '4', '3']);
    const txt = execFileSync('sh', ['-c', `cd ${OUT} && timeout 120 soffice --headless --convert-to 'txt:Text (encoded):UTF8' --outdir ${OUT} ${p} >/dev/null 2>&1; cat ${join(OUT, 'headings9.txt')}`]).toString();
    expect(txt).toMatch(/I\.1\.1\.1\.\s*Bốn/);
    expect(txt).toMatch(/I\.1\.1\.1\.1\.\s*Năm/);
    const r = await readDocx(bytes);
    expect(r.html).toMatch(/<p[^>]*data-outline="5"[^>]*>(<[^>]+>)*Năm/);
    expect(r.html).toMatch(/data-ps="DeMucX"[^>]*data-outline="4"|data-outline="4"[^>]*data-ps="DeMucX"/);
    expect(r.html).not.toMatch(/<ol|<ul/);
    expect(r.headNum?.lv[3].text).toBe('%1.%2.%3.%4.');
    expect(r.styles?.find((x) => x.id === 'DeMucX')?.para.outline).toBe(4);
  });

  it('Vị trí dấu/số và chữ: kiểu có dấu đầu dòng và đánh số đề mục chỉnh được khoảng từ lề đến dấu, từ dấu đến chữ (như Word)', async () => {
    // kiểu: lề trái = vị trí chữ, thụt treo = khoảng từ dấu đến chữ; dấu rộng bằng khoảng treo, không đệm thêm
    const css = styleCss([{ id: 'Gach2', name: 'Gạch 2', type: 'para', base: 'Normal', font: {}, para: { left: 2.13, first: -1.5, num: { kind: 'bullet', sym: '–' } }, mod: true, quick: true }]);
    expect(css).toMatch(/\[data-ps="Gach2"\]\{[^}]*margin-left:2.13cm[^}]*text-indent:-1.5cm/);
    expect(css).not.toMatch(/\[data-ps="Gach2"\]\{[^}]*padding-left/);
    expect(css).toMatch(/\[data-ps="Gach2"\]:not\(li,\[data-nonum\]\)::before\{[^}]*min-width:var\(--hnt,var\(--hang,1.5cm\)\)/);
    // đề mục: cấp 1 số cách lề 0, chữ cách số 1,27 cm; cấp 2 số cách lề 0,63 cm, chữ cách số 1 cm
    const base = HEAD_NUMS.find((h) => h.id === 'roman-dec')!;
    const spec = { ...base, id: 'custom', lv: base.lv.map((l, i) => (i === 0 ? { ...l, at: 0, gap: 1.27 } : i === 1 ? { ...l, at: 0.63, gap: 1 } : l)) };
    const hc = headNumCss(spec);
    expect(hc).toMatch(/h1:not\(\.title\)[^{]*\)\[data-hn\][^{]*::before\{content:attr\(data-hn\)[^}]*min-width:var\(--hnt, 1.27cm\)/);
    expect(hc).toMatch(/h2:not\(\[data-outline\]\)[^{]*\)\{margin-left:1.63cm;text-indent:-1cm\}/);
    expect(hc).toMatch(/h3:not\(\[data-outline\]\)[^{]*\)\[data-hn\][^{]*::before\{content:[^}]*"\\00a0"\}/); // cấp chưa đặt: một khoảng trắng như cũ
    const m: DocxModel = {
      html: '<h1>Mở đầu</h1><h2>Phạm vi</h2><p data-ps="Gach2">Ý một</p>',
      setup: { ...DEFAULT_SETUP_BASE, diffFirst: false }, hf: { def: hf, first: hf, even: hf } as DocxModel['hf'], comments: [], footnotes: [], title: 'Vị trí số',
      headNum: spec, styles: [{ id: 'Gach2', name: 'Gạch 2', type: 'para', base: 'Normal', font: {}, para: { left: 2.13, first: -1.5, num: { kind: 'bullet', sym: '–' } }, mod: true, quick: true }],
    };
    const bytes = await writeDocx(m);
    const p = join(OUT, 'numpos.docx');
    writeFileSync(p, bytes);
    const num = execFileSync('python3', ['-I', '-c', `import sys, zipfile; print(zipfile.ZipFile(sys.argv[1]).read('word/numbering.xml').decode())`, p]).toString();
    expect(num).toMatch(/<w:lvl w:ilvl="0">(?:(?!<\/w:lvl>).)*<w:ind w:left="720" w:hanging="720"\/>/); // 1,27 cm = 720 twip, theo sau bằng tab
    expect(num).toMatch(/<w:lvl w:ilvl="1">(?:(?!<\/w:lvl>).)*<w:ind w:left="924" w:hanging="567"\/>/);
    expect(num).toMatch(/<w:lvl w:ilvl="2">(?:(?!<\/w:lvl>).)*<w:suff w:val="space"\/>/);
    expect(num).toMatch(/<w:pStyle w:val="Gach2"\/>(?:(?!<\/w:lvl>).)*<w:ind w:left="1208" w:hanging="850"\/>/);
    const txt = execFileSync('sh', ['-c', `cd ${OUT} && timeout 120 soffice --headless --convert-to 'txt:Text (encoded):UTF8' --outdir ${OUT} ${p} >/dev/null 2>&1; cat ${join(OUT, 'numpos.txt')}`]).toString();
    expect(txt).toMatch(/I\.\s+Mở đầu/);
    expect(txt).toMatch(/I\.1\.\s+Phạm vi/);
    const r = await readDocx(bytes);
    expect(r.headNum?.lv[0]).toMatchObject({ at: 0, gap: 1.27 });
    expect(r.headNum?.lv[1]).toMatchObject({ at: 0.63, gap: 1 });
    expect(r.headNum?.lv[2].gap).toBeUndefined();
    const g = r.styles?.find((x) => x.id === 'Gach2');
    expect(g?.para).toMatchObject({ left: 2.13, first: -1.5 });
  });

  it('mở tệp Word: kiểu dựng sẵn giữ đúng định dạng gốc (Heading không màu → đen), mọi kiểu của tệp nạp vào ngăn Kiểu', async () => {
    const f = join(OUT, 'goc-heading.docx');
    execFileSync('python3', ['-I', '-c', `
import docx
from docx.shared import Pt
d = docx.Document()
h = d.styles['Heading 1']
h.font.color.rgb = None
h.font.color.theme_color = None
rpr = h.element.get_or_add_rPr()
for c in rpr.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}color'): rpr.remove(c)
h.font.size = Pt(16); h.font.name = 'Times New Roman'
rf = rpr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts')
for k in list(rf.attrib):
    if 'Theme' in k or 'theme' in k: del rf.attrib[k]
s = d.styles.add_style('Ghi chu goc', 1); s.font.italic = True; s.font.size = Pt(11)
d.add_heading('Chuong 1', 1)
d.add_paragraph('Noi dung')
d.save(${JSON.stringify(f)})
`]);
    const { readFileSync } = await import('node:fs');
    const r = await readDocx(new Uint8Array(readFileSync(f)).buffer);
    const h1 = r.styles?.find((x) => x.id === 'Heading1');
    expect(h1?.font).toMatchObject({ size: 16, color: '#000000', bold: true });
    expect(h1?.font.family).toMatch(/Times New Roman/);
    expect(h1?.mod).toBeFalsy();
    // kiểu tự tạo chưa dùng trong bài vẫn có trong ngăn Kiểu
    expect(r.styles?.some((x) => x.name === 'Ghi chu goc')).toBe(true);
    // CSS kiểu dựng sẵn của tệp đè màu chủ đề của P.Office
    expect(styleCss(r.styles ?? [])).toMatch(/h1:not\(\.title\):not\(\[data-ps\]\)\{[^}]*color:#000000/);
  });
});

