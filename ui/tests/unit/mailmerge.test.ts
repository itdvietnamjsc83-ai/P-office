/* Trộn thư (Writer › Thư tín): đọc nguồn dữ liệu CSV/XLSX, lọc/sắp xếp, trộn, trường MERGEFIELD trong DOCX */
import { describe, it, expect } from 'vitest';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import {
  activeRows, applyPreview, dataFromGrid, decodeText, docFields, duplicateRows, fieldNames, mergedHtml, mfHtml, normalizeFields,
  parseCsv, passFilter, toCsv, xlsxTables, MM_EMPTY, type MMState,
} from '../../src/apps/writer/mailmerge';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { DEFAULT_SETUP_BASE } from '../../src/apps/writer/layout';

const OUT = join(__dirname, '..', 'out');
mkdirSync(OUT, { recursive: true });
const docOf = (html: string) => new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html').body;
const hf = { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } as const;

describe('Trộn thư – nguồn dữ liệu', () => {
  it('CSV: dò dấu phân cách ; , Tab, ngoặc kép, xuống dòng trong ô, BOM UTF-8', () => {
    const t = '\uFEFFHọ và tên;Địa chỉ;Số tiền\r\n"Nguyễn Văn A";"12 Lê Lợi\nQuận 1";1.250.000\r\nTrần Thị B;"Hà Nội; Việt Nam";"3,5"\r\n';
    const g = parseCsv(t);
    expect(g).toEqual([['Họ và tên', 'Địa chỉ', 'Số tiền'], ['Nguyễn Văn A', '12 Lê Lợi\nQuận 1', '1.250.000'], ['Trần Thị B', 'Hà Nội; Việt Nam', '3,5']]);
    expect(parseCsv('a,b\n1,"x ""y"""\n')).toEqual([['a', 'b'], ['1', 'x "y"']]);
    expect(parseCsv('a\tb\n1\t2')).toEqual([['a', 'b'], ['1', '2']]);
    expect(decodeText(new TextEncoder().encode('Đà Nẵng').buffer as ArrayBuffer)).toBe('Đà Nẵng');
    const back = parseCsv(toCsv({ fields: ['A', 'B'], rows: [['x,y', 'dòng 1\ndòng 2']] }));
    expect(back).toEqual([['A', 'B'], ['x,y', 'dòng 1\ndòng 2']]);
  });
  it('tên trường như Word: dấu cách → gạch dưới, không trùng; không có tiêu đề → F1, F2…; bỏ hàng trống', () => {
    expect(fieldNames(['Họ và tên', 'Địa chỉ', 'Họ và tên', ''])).toEqual(['Họ_và_tên', 'Địa_chỉ', 'Họ_và_tên2', 'F4']);
    const d = dataFromGrid('a.csv', [['Tên', 'Tuổi'], ['An', '30'], ['', ''], ['Bình']], true);
    expect(d.fields).toEqual(['Tên', 'Tuổi']);
    expect(d.rows).toEqual([['An', '30'], ['Bình', '']]);
    const n = dataFromGrid('a.csv', [['An', '30']], false);
    expect(n.fields).toEqual(['F1', 'F2']); expect(n.rows.length).toBe(1);
  });
  it('XLSX: mỗi trang tính một bảng, giá trị hiện như trên ô (ngày, tiền, công thức)', async () => {
    const p = join(OUT, 'mm-src.xlsx');
    execFileSync('python3', ['-I', '-c', `
import sys, openpyxl, datetime
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Khách hàng'
ws.append(['Họ và tên', 'Ngày sinh', 'Số tiền', 'Thưởng'])
ws.append(['Nguyễn Văn A', datetime.date(1990, 5, 3), 1250000, '=C2*10%'])
ws.append(['Trần Thị B', datetime.date(1985, 12, 25), 300000, '=C3*10%'])
ws['B2'].number_format = 'dd/mm/yyyy'; ws['B3'].number_format = 'dd/mm/yyyy'
ws['C2'].number_format = '#,##0'; ws['C3'].number_format = '#,##0'
wb.create_sheet('Trống')
wb.save(sys.argv[1])`, p]);
    const t = await xlsxTables(readFileSync(p).buffer as ArrayBuffer);
    expect(t.map((x) => x.name)).toEqual(['Khách hàng', 'Trống']);
    const d = dataFromGrid('mm-src.xlsx', t[0].grid, true, t[0].name);
    expect(d.fields).toEqual(['Họ_và_tên', 'Ngày_sinh', 'Số_tiền', 'Thưởng']);
    expect(d.rows[0][0]).toBe('Nguyễn Văn A');
    expect(d.rows[0][1]).toBe('03/05/1990');
    expect(d.rows[0][2]).toBe('1.250.000');
    expect(d.rows[0][3]).toBe('125000');
    expect(t[1].grid.length).toBe(0);
  });
});

describe('Trộn thư – lọc, sắp xếp, trộn', () => {
  const data = { src: 'ds.csv', fields: ['Tên', 'Tỉnh', 'Điểm'], rows: [['An', 'Huế', '8,5'], ['Bình', 'Hà Nội', '10'], ['Chi', 'Huế', '7'], ['Dũng', '', '9'], ['an', 'huế', '8,5']] };
  const st = (x: Partial<MMState>): MMState => ({ ...MM_EMPTY, type: 'letters', data, ...x });
  it('lọc Và/Hoặc, so sánh số kiểu Việt Nam, Trống/Không trống, sắp xếp nhiều khóa, bỏ chọn', () => {
    expect(activeRows(st({ filter: [{ join: 'and', field: 'Tỉnh', cmp: 'eq', value: 'huế' }] }))).toEqual([0, 2, 4]);
    expect(activeRows(st({ filter: [{ join: 'and', field: 'Tỉnh', cmp: 'eq', value: 'Huế' }, { join: 'and', field: 'Điểm', cmp: 'gt', value: '8' }] }))).toEqual([0, 4]);
    expect(activeRows(st({ filter: [{ join: 'and', field: 'Tỉnh', cmp: 'eq', value: 'Hà Nội' }, { join: 'or', field: 'Tỉnh', cmp: 'empty', value: '' }] }))).toEqual([1, 3]);
    expect(activeRows(st({ filter: [{ join: 'and', field: 'Tên', cmp: 'contains', value: 'n' }] }))).toEqual([0, 1, 3, 4]);
    expect(activeRows(st({ sort: [{ field: 'Điểm', desc: true }] }))).toEqual([1, 3, 0, 4, 2]);
    expect(activeRows(st({ sort: [{ field: 'Tỉnh', desc: false }, { field: 'Điểm', desc: false }] }))).toEqual([3, 1, 2, 0, 4]);
    expect(activeRows(st({ off: [1, 3] }))).toEqual([0, 2, 4]);
    expect(passFilter(data, data.rows[3], [{ join: 'and', field: 'Tỉnh', cmp: 'notempty', value: '' }])).toBe(false);
    expect(duplicateRows(data)).toEqual([0, 4]);
  });
  it('xem trước thay chữ trong trường, chuẩn hóa về «Tên»; trộn Thư = ngắt section giữa người nhận, Thư mục nối liền', async () => {
    const b = docOf(`<p>Kính gửi ${mfHtml('Tên')} (<b>${mfHtml('Tỉnh')}</b>), điểm ${mfHtml('Điểm')}.</p><p id="x">Trân trọng</p>`);
    expect(docFields(b)).toEqual(['Tên', 'Tỉnh', 'Điểm']);
    applyPreview(b, data, 1);
    expect(b.textContent).toBe('Kính gửi Bình (Hà Nội), điểm 10.Trân trọng');
    normalizeFields(b);
    expect(b.textContent).toBe('Kính gửi «Tên» («Tỉnh»), điểm «Điểm».Trân trọng');
    applyPreview(b, data, 0);
    const html = (await mergedHtml(b.innerHTML, data, [0, 1, 2], 'letters'))!;
    const m = docOf(html);
    expect(m.querySelectorAll('.brk[data-brk="sec-next"]').length).toBe(2);
    expect(m.querySelectorAll('.mf').length).toBe(0);
    expect(m.textContent).toContain('Kính gửi An (Huế), điểm 8,5.');
    expect(m.textContent).toContain('Kính gửi Chi (Huế), điểm 7.');
    expect(m.querySelector('b')?.textContent).toBe('Huế');
    expect([...m.querySelectorAll('[id]')].map((e) => e.id)).toEqual(['x', 'x_2', 'x_3']);
    const dir = docOf((await mergedHtml(b.innerHTML, data, [0, 1], 'directory'))!);
    expect(dir.querySelectorAll('.brk').length).toBe(0);
    expect(dir.querySelectorAll('p').length).toBe(4);
  });
});

describe('Trộn thư – DOCX', () => {
  it('ghi trường trộn thành MERGEFIELD «Tên» (kể cả khi đang xem trước), đọc lại thành trường; đọc MERGEFIELD trường phức của Word', async () => {
    const body = docOf(`<p>Kính gửi ${mfHtml('Họ_và_tên')}, địa chỉ ${mfHtml('Địa chỉ')}</p>`);
    applyPreview(body, { src: 'x', fields: ['Họ_và_tên', 'Địa chỉ'], rows: [['Nguyễn Văn A', 'Huế']] }, 0);
    const m: DocxModel = { html: body.innerHTML, setup: { ...DEFAULT_SETUP_BASE, diffFirst: false }, hf: { def: hf, first: hf, even: hf } as DocxModel['hf'], comments: [], footnotes: [], title: 'Thư' };
    const bytes = await writeDocx(m);
    const p = join(OUT, 'mm-main.docx'); writeFileSync(p, bytes);
    const x = execFileSync('python3', ['-I', '-c', 'import sys, zipfile; print(zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode())', p]).toString();
    expect(x).toContain('MERGEFIELD Họ_và_tên');
    expect(x).toContain('MERGEFIELD &quot;Địa chỉ&quot;');
    expect(x).toContain('«Họ_và_tên»');
    expect(x).not.toContain('Nguyễn Văn A');
    const back = docOf((await readDocx(readFileSync(p))).html);
    expect([...back.querySelectorAll<HTMLElement>('.mf')].map((e) => e.dataset.mf)).toEqual(['Họ_và_tên', 'Địa chỉ']);
    expect(back.textContent).toContain('Kính gửi «Họ_và_tên», địa chỉ «Địa chỉ»');
    // Word ghi trường phức: fldChar begin / instrText / separate / kết quả / end
    const w = join(OUT, 'mm-word.docx');
    execFileSync('python3', ['-I', '-c', `
import sys
from docx import Document
from docx.oxml import parse_xml
d = Document(); p = d.add_paragraph('Kính gửi ')
ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
for x in ['<w:r %s><w:fldChar w:fldCharType="begin"/></w:r>' % ns, '<w:r %s><w:instrText xml:space="preserve"> MERGEFIELD Ten_khach \\\\* MERGEFORMAT </w:instrText></w:r>' % ns,
          '<w:r %s><w:fldChar w:fldCharType="separate"/></w:r>' % ns, '<w:r %s><w:t>Lan</w:t></w:r>' % ns, '<w:r %s><w:fldChar w:fldCharType="end"/></w:r>' % ns]:
    p._p.append(parse_xml(x))
d.save(sys.argv[1])`, w]);
    const wb = docOf((await readDocx(readFileSync(w))).html);
    const f = wb.querySelector<HTMLElement>('.mf');
    expect(f?.dataset.mf).toBe('Ten_khach');
    expect(f?.textContent).toBe('«Ten_khach»');
  });
});
