/* L8: Phương trình – dạng tuyến tính ↔ cây ↔ MathML ↔ OMML; ghi DOCX (m:oMath / m:oMathPara) và đọc lại, giữ XML gốc khi chưa sửa */
import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync, readFileSync, rmSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import JSZip from 'jszip';
import { BUILTIN_EQ, PH, autoCorrect, fromOmml, ommlOf, parseLinear, toLinear, toMathML, type M } from '../../src/apps/writer/math';
import { EQ_STRUCTS } from '../../src/apps/writer/equation';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { DEFAULT_SETUP_BASE } from '../../src/apps/writer/layout';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const ommlEl = (xml: string) => new DOMParser().parseFromString(`<r xmlns:m="${M_NS}" xmlns:w="${W_NS}">${xml}</r>`, 'application/xml').documentElement.firstElementChild!;
const docOf = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html').body;
const hf = { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } as const;
const model = (html: string): DocxModel => ({ html, setup: { ...DEFAULT_SETUP_BASE, diffFirst: false }, hf: { def: hf, first: hf, even: hf } as DocxModel['hf'], comments: [], footnotes: [], title: 'Phương trình' });

describe('Phương trình – phân tích dạng tuyến tính', () => {
  it('phân số, chỉ số, căn, toán tử lớn, ngoặc, ma trận, hàm, dấu phụ', () => {
    expect(parseLinear('a/b')).toEqual({ t: 'frac', a: { t: 'i', v: 'a' }, b: { t: 'i', v: 'b' } });
    const q = parseLinear('x=(-b±√(b^2-4ac))/2a') as Extract<M, { t: 'row' }>;
    const fr = q.k[2] as Extract<M, { t: 'frac' }>;
    expect(fr.t).toBe('frac');
    expect(toLinear(fr.b)).toBe('2a'); // mẫu số "dính liền" như UnicodeMath
    expect(toMathML(fr.a)).toContain('<msqrt>');
    expect(parseLinear('x_i^2')).toMatchObject({ t: 'scr', sub: { v: 'i' }, sup: { v: '2' } });
    expect(parseLinear('√(3&x)')).toMatchObject({ t: 'rad', deg: { v: '3' }, e: { v: 'x' } });
    expect(parseLinear('∑_(k=0)^n k')).toMatchObject({ t: 'nary', op: '∑', sup: { v: 'n' }, e: { v: 'k' } });
    expect(parseLinear('■(1&0@0&1)')).toMatchObject({ t: 'mat', rows: [[{ v: '1' }, { v: '0' }], [{ v: '0' }, { v: '1' }]] });
    expect(parseLinear('(n¦k)')).toMatchObject({ t: 'delim', o: '(', e: { t: 'frac', nobar: true } });
    expect(parseLinear('sin θ')).toMatchObject({ t: 'func', name: 'sin', e: { v: 'θ' } });
    expect(parseLinear('\\vec v')).toMatchObject({ t: 'acc', e: { v: 'v' } });
    expect(parseLinear(`${PH}/${PH}`)).toMatchObject({ t: 'frac', a: { v: PH }, b: { v: PH } });
  });
  it('Tự sửa toán học: \\alpha → α, \\le → ≤', () => {
    expect(autoCorrect('\\alpha+\\beta \\le \\infty')).toBe('α+β ≤ ∞');
    expect(autoCorrect('\\hat x')).toBe('\\hat x'); // dấu phụ giữ để phân tích
  });
  it('mọi phương trình có sẵn và mẫu Cấu trúc: OMML → đọc lại → cùng MathML', () => {
    const all = [...BUILTIN_EQ.map((b) => b.lin), ...EQ_STRUCTS.flatMap((s) => s.items.map((i) => i.lin))];
    expect(all.length).toBeGreaterThan(80);
    for (const lin of all) {
      const mm = toMathML(parseLinear(lin));
      expect(mm, lin).not.toContain('undefined');
      const back = toLinear(fromOmml(ommlEl(ommlOf(lin))));
      expect(toMathML(parseLinear(back)), `${lin} → ${back}`).toBe(mm);
    }
  });
  it('Hiển thị + căn lề → m:oMathPara có m:jc', () => {
    expect(ommlOf('a^2', true)).toMatch(/^<m:oMathPara><m:oMath>/);
    expect(ommlOf('a^2', true, 'left')).toContain('<m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>');
  });
});

describe('Phương trình – DOCX', () => {
  it('ghi m:oMath (cùng dòng) và m:oMathPara (hiển thị), đọc lại thành khung sửa được', async () => {
    const html = `<p>Diện tích <span class="eq" contenteditable="false" data-lin="A=πr^2"></span> của hình tròn.</p>
<p><span class="eq disp" contenteditable="false" data-lin="x=(-b±√(b^2-4ac))/2a"></span></p>
<p><span class="eq disp" contenteditable="false" data-lin="∑_(i=1)^n i=(n(n+1))/2" data-jc="left"></span></p>
<p><span class="eq" contenteditable="false" data-lin=""></span>Phương trình trống không ghi.</p>`;
    const bytes = await writeDocx(model(html));
    const p = join(OUT, 'eq.docx'); writeFileSync(p, bytes);
    const x = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
    expect((x.match(/<m:oMathPara>/g) ?? []).length).toBe(2);
    expect((x.match(/<m:oMath>/g) ?? []).length).toBe(3);
    expect(x).toContain('<m:rad>');
    expect(x).toContain('<m:nary>');
    expect(x).toContain('<m:jc m:val="left"/>');
    // python-docx mở được
    execFileSync('python3', ['-I', '-c', 'import sys; from docx import Document; Document(sys.argv[1])', p]);
    const f = await readDocx(bytes);
    const b = docOf(f.html);
    const eqs = Array.from(b.querySelectorAll<HTMLElement>('span.eq'));
    expect(eqs.map((e) => e.dataset.lin)).toEqual(['A=πr^2', 'x=(-b±√(b^2-4ac))/2a', '∑_(i=1)^n i=n(n+1)/2']); // dạng tuyến tính tương đương (bỏ ngoặc thừa như UnicodeMath)
    expect(eqs.map((e) => e.classList.contains('disp'))).toEqual([false, true, true]);
    expect(eqs[2].dataset.jc).toBe('left');
    expect(eqs[0].querySelector('math')).toBeTruthy();
    expect(f.unsupported.join(' ')).not.toMatch(/Công thức/);
  });
  it('phương trình Word chưa sửa giữ nguyên XML gốc khi lưu lại; đã sửa thì ghi OMML mới', async () => {
    const zip = await JSZip.loadAsync(await writeDocx(model('<p>Gốc: <span class="eq" contenteditable="false" data-lin="x"></span></p>')));
    const doc = await zip.file('word/document.xml')!.async('string');
    // tiêm phương trình kiểu Word có phần tử P.Office chưa dựng lại được (m:groupChr) và thuộc tính riêng
    const orig = '<m:oMath><m:groupChr><m:groupChrPr><m:chr m:val="⏟"/></m:groupChrPr><m:e><m:r><m:t>a+b</m:t></m:r></m:e></m:groupChr><m:r><m:t>=c</m:t></m:r></m:oMath>';
    zip.file('word/document.xml', doc.replace(/<m:oMath>.*?<\/m:oMath>/, orig));
    const f = await readDocx(await zip.generateAsync({ type: 'uint8array' }));
    const b = docOf(f.html);
    const eq = b.querySelector<HTMLElement>('span.eq')!;
    expect(eq.dataset.lin).toBe('a+b=c');
    const again = async (h: string) => (await JSZip.loadAsync(await writeDocx({ ...f, html: h }))).file('word/document.xml')!.async('string');
    expect(await again(b.innerHTML)).toContain('m:groupChr');
    eq.dataset.lin = 'a+b=d';
    const x2 = await again(b.innerHTML);
    expect(x2).not.toContain('m:groupChr');
    expect(x2).toContain('<m:t>d</m:t>');
  });
  it('LibreOffice nhận phương trình thành đối tượng công thức', () => {
    const p = join(OUT, 'eq.docx');
    rmSync(join(OUT, 'eq.odt'), { force: true });
    execFileSync('soffice', ['--headless', '--convert-to', 'odt', '--outdir', OUT, p], { stdio: 'ignore', timeout: 120000 });
    const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile
z = zipfile.ZipFile(sys.argv[1])
objs = [n for n in z.namelist() if n.startswith('Object') and n.endswith('content.xml')]
print(json.dumps({'n': len(objs), 'math': sum(1 for n in objs if b'<math' in z.read(n))}))`, join(OUT, 'eq.odt')]).toString());
    expect(j.n).toBe(3);
    expect(j.math).toBe(3);
    expect(readFileSync(join(OUT, 'eq.odt')).length).toBeGreaterThan(1000);
  });
});
