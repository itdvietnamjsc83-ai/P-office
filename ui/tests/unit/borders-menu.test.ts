/* Menu Viền như Word (góp ý chạy thử 1.0.0): viền ô theo vùng chọn (dưới/trên/trái/phải/tất cả/ngoài/trong/ngang/dọc/chéo),
   bấm lại để bỏ; viền chéo ghi DOCX tl2br/tr2bl và đọc lại; biểu tượng menu tra theo nhãn */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { setCellBorders } from '../../src/apps/writer/TableTools';
import { readDocx } from '../../src/apps/writer/docx-read';
import { writeDocx } from '../../src/apps/writer/docx-write';
import type { DocxModel } from '../../src/apps/writer/docx-common';
import { DEFAULT_SETUP_BASE } from '../../src/apps/writer/layout';
import { autoIcon } from '../../src/shell/menu-icons';

const hf = { hdr: ['', '', ''], ftr: ['', '', ''], hs: 'plain', fs: 'plain' } as const;
const table = () => {
  document.body.innerHTML = '<table class="tbl">' + [0, 1, 2].map((r) => '<tr>' + [0, 1, 2].map((c) => `<td>${r}${c}</td>`).join('') + '</tr>').join('') + '</table>';
  const t = document.querySelector('table')!;
  // bảng không viền (như tệp Word không kẻ khung)
  t.querySelectorAll('td').forEach((td) => (td.style.border = 'none'));
  return (r: number, c: number) => t.rows[r].cells[c];
};
const on = (td: HTMLElement, sd: string) => { const v = td.style.getPropertyValue(`border-${sd}-style`); return !!v && v !== 'none'; };

describe('Menu Viền', () => {
  it('viền ô theo vùng chọn như Word, bấm lại để bỏ', () => {
    const at = table();
    const sel = [at(0, 0), at(0, 1), at(1, 0), at(1, 1)]; // vùng 2×2 góc trên trái
    setCellBorders(sel, 'outside');
    expect(on(at(0, 0), 'top') && on(at(0, 0), 'left') && on(at(1, 1), 'bottom') && on(at(1, 1), 'right')).toBe(true);
    expect(on(at(0, 0), 'right') || on(at(0, 0), 'bottom')).toBe(false); // cạnh trong chưa kẻ
    setCellBorders(sel, 'inside');
    expect(on(at(0, 0), 'right') && on(at(0, 0), 'bottom') && on(at(1, 1), 'top') && on(at(1, 1), 'left')).toBe(true);
    setCellBorders(sel, 'outside'); // bấm lại → bỏ viền ngoài, giữ viền trong
    expect(on(at(0, 0), 'top')).toBe(false);
    expect(on(at(0, 0), 'right')).toBe(true);
    // bỏ viền dưới của vùng thì bỏ luôn viền trên của ô kề bên (bảng gộp viền)
    setCellBorders([at(2, 0)], 't');
    expect(on(at(2, 0), 'top')).toBe(true);
    setCellBorders([at(1, 0)], 'b');
    expect(on(at(1, 0), 'bottom')).toBe(true);
    setCellBorders([at(1, 0)], 'b');
    expect(on(at(1, 0), 'bottom')).toBe(false);
    expect(on(at(2, 0), 'top')).toBe(false);
    // viền trong ngang / dọc, chéo
    setCellBorders([at(2, 0), at(2, 1), at(2, 2)], 'v');
    expect(on(at(2, 0), 'right') && on(at(2, 1), 'left') && on(at(2, 1), 'right')).toBe(true);
    expect(on(at(2, 0), 'left')).toBe(false);
    setCellBorders([at(2, 2)], 'd');
    expect(at(2, 2).dataset.diag).toBe('down');
    setCellBorders([at(2, 2)], 'd');
    expect(at(2, 2).dataset.diag).toBeUndefined();
    setCellBorders(sel, 'none');
    expect(sel.some((td) => ['top', 'bottom', 'left', 'right'].some((sd) => on(td, sd)))).toBe(false);
  });

  it('viền chéo ô ghi DOCX (tl2br/tr2bl) và đọc lại', async () => {
    const m: DocxModel = {
      html: '<table class="tbl"><tr><td data-diag="down" style="border:1px solid #000">A</td><td data-diag="up" style="border:1px solid #000">B</td></tr></table><p>Sau bảng</p>',
      setup: { ...DEFAULT_SETUP_BASE, diffFirst: false }, hf: { def: hf, first: hf, even: hf } as DocxModel['hf'], comments: [], footnotes: [], title: 'Viền',
    };
    const bytes = await writeDocx(m);
    const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
    expect(xml).toMatch(/<w:tcBorders>(?:(?!<\/w:tcBorders>).)*<w:tl2br w:val="single"/);
    expect(xml).toMatch(/<w:tr2bl w:val="single"/);
    const d = await readDocx(bytes);
    expect(d.html).toMatch(/<td[^>]*data-diag="down"/);
    expect(d.html).toMatch(/<td[^>]*data-diag="up"/);
  });

  it('biểu tượng menu tra theo nhãn', () => {
    for (const l of ['Viền dưới', 'Viền trên', 'Viền trái', 'Viền phải', 'Không viền', 'Tất cả viền', 'Viền ngoài', 'Viền trong', 'Viền trong ngang', 'Viền trong dọc',
      'Viền chéo xuống', 'Viền chéo lên', 'Đường kẻ ngang', 'Cắt', 'Dán', 'Heading 7', '1,15', 'Bảng 3 cột × 4 hàng', 'Chèn hàng phía dưới'])
      expect(autoIcon(l), l).toBeTruthy();
    expect(autoIcon('Nhãn không có biểu tượng')).toBeUndefined();
  });
});
