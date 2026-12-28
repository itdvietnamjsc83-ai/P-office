// @vitest-environment jsdom
/** Chọn ô bảng như Word (góp ý 23/12/2026): vùng chữ nhật có ô gộp, đi theo mũi tên, trọn hàng/cột, bảng chép ra bộ nhớ tạm */
import { describe, it, expect } from 'vitest';
import { cellPair, cellRect, cellsToClip, clearCell, clipTable, pasteCells, stepCell, wholeLines } from '../../src/apps/writer/cell-select';

const make = () => {
  document.body.innerHTML = '<table><tbody><tr><td id="a">a</td><td id="b" colspan="2">b</td></tr>'
    + '<tr><td id="c" rowspan="2">c</td><td id="d">d</td><td id="e">e<table><tbody><tr><td id="n1">n1</td><td id="n2">n2</td></tr></tbody></table></td></tr>'
    + '<tr class="pg-gap"><td></td></tr><tr><td id="f">f</td><td id="g">g</td></tr></tbody></table><p id="p">x</p>';
  return (id: string) => document.getElementById(id) as HTMLTableCellElement;
};
const ids = (cs: HTMLElement[]) => cs.map((c) => c.id).join('');

describe('chọn ô bảng', () => {
  it('vùng chữ nhật nới cho trọn ô gộp', () => {
    const $ = make();
    expect(ids(cellRect($('d'), $('g')))).toBe('defg');
    expect(ids(cellRect($('a'), $('d')))).toBe('abcdefg'); // ô b gộp ngang, ô c gộp dọc
  });
  it('hai ô chung bảng trong cùng; cùng một ô hoặc ngoài bảng thì không', () => {
    const $ = make();
    expect(cellPair($('n1').firstChild, $('n2').firstChild)!.map((c) => c.id)).toEqual(['n1', 'n2']);
    expect(cellPair($('n1'), $('d'))!.map((c) => c.id)).toEqual(['e', 'd']);
    expect(cellPair($('a').firstChild, $('a'))).toBeNull();
    expect(cellPair($('a'), $('p'))).toBeNull();
  });
  it('mũi tên đi sang ô kề, bỏ qua hàng khoảng chia trang', () => {
    const $ = make();
    expect(stepCell($('e'), 'ArrowDown')?.id).toBe('g');
    expect(stepCell($('d'), 'ArrowLeft')?.id).toBe('c');
    expect(stepCell($('a'), 'ArrowUp')).toBeNull();
  });
  it('nhận ra chọn trọn hàng, trọn cột', () => {
    const $ = make();
    expect(wholeLines([$('a'), $('b')])).toBe('row');
    expect(wholeLines([$('a'), $('c')])).toBe('col');
    expect(wholeLines([$('d'), $('e')])).toBeNull();
  });
  it('sao chép đúng các ô; xóa nội dung giữ đoạn đầu và định dạng', () => {
    const $ = make();
    $('d').classList.add('tsel');
    const r = cellsToClip([$('d'), $('f')]);
    expect(r.text).toBe('d\nf');
    expect((r.html.match(/<td/g) ?? []).length).toBe(2);
    expect(r.html).not.toContain('tsel');
    $('d').innerHTML = '<p style="text-align:center">1</p><p>2</p>';
    clearCell($('d'));
    expect($('d').innerHTML).toBe('<p style="text-align:center"><br></p>');
  });
  const grid = (rows: string[]) => `<table><tbody>${rows.map((r) => '<tr>' + r.split(' ').map((x) => `<td>${x === '.' ? '<br>' : x}</td>`).join('') + '</tr>').join('')}</tbody></table>`;
  const put = (rows: string[]) => { document.body.innerHTML = grid(rows); return document.querySelector('table')!; };
  const txt = (t: HTMLTableElement) => Array.from(t.rows).map((r) => Array.from(r.cells).map((c) => c.textContent || '.').join(' '));
  const clip = (rows: string[], kind?: string) => { const t = clipTable(grid(rows))!; if (kind) t.dataset.poCells = kind; return t; };
  it('dán một phần: ghi đè từ ô có con trỏ, thiếu hàng/cột thì thêm', () => {
    const t = put(['1 2 3', '4 5 6']);
    expect(pasteCells(clip(['a b', 'c d'], 'part'), [], t.rows[1].cells[2])!.length).toBe(4);
    expect(txt(t)).toEqual(['1 2 3 .', '4 5 a b', '. . c d']);
  });
  it('dán trọn hàng: chèn hàng mới phía trên, không mất nội dung cũ', () => {
    const t = put(['1 2 3', '4 5 6']);
    pasteCells(clip(['a b c'], 'rows'), [], t.rows[1].cells[0]);
    expect(txt(t)).toEqual(['1 2 3', 'a b c', '4 5 6']);
  });
  it('dán vào các ô đang chọn: lặp cho kín vùng khi là bội số', () => {
    const t = put(['1 2 3', '4 5 6']);
    pasteCells(clip(['x'], 'part'), [t.rows[0].cells[0], t.rows[0].cells[1], t.rows[1].cells[0], t.rows[1].cells[1]], null);
    expect(txt(t)).toEqual(['x x 3', 'x x 6']);
  });
  it('chép từ chương trình khác: đủ chỗ thì thay dữ liệu từng ô; không đủ chỗ mà ô có chữ thì để dán như thường; có chữ ngoài bảng thì không coi là vùng ô', () => {
    const t = put(['1 . .', '4 . .']);
    pasteCells(clip(['a b', 'c d']), [], t.rows[0].cells[1]);
    expect(txt(t)).toEqual(['1 a b', '4 c d']);
    pasteCells(clip(['x y']), [], t.rows[0].cells[0]); // thay, không ghép (W134)
    expect(txt(t)).toEqual(['x y b', '4 c d']);
    expect(pasteCells(clip(['a b']), [], t.rows[0].cells[2])).toBeNull();
    expect(clipTable('<p>x</p>' + grid(['a']))).toBeNull();
  });
});
