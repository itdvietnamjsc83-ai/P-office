/* Bảng do P.Office tạo mới (Chèn › Bảng, Bảng nhanh, Chuyển văn bản thành bảng, Vẽ bảng) và lệnh Kiểu bảng.
   Bảng mới phải có đúng cấu trúc như khi đọc lại từ tệp Word (docx-read): ô chứa đoạn văn của Normal, lề trong ô 0 / 5,4 pt, lưới cột
   ghi rõ bề rộng – không thì cỡ chữ, khoảng cách đoạn và độ rộng cột đổi khác sau khi lưu rồi mở lại (thử trên Tập 5, 6, 8). */
import { gridWidths, setGrid } from './TableTools';

const BLOCK = /^(P|H[1-6]|UL|OL|TABLE|DIV|BLOCKQUOTE|PRE)$/;
/** lề trong ô mặc định của Word (twip): trên, trái, dưới, phải */
const CM = '0,108,0,108';
const CM_CSS = '0pt max(0px, 5.4pt - .5px + .03px) 0pt max(0px, 5.4pt - .5px)';

/** mỗi ô là một dãy đoạn văn như Word: gom chữ nằm trực tiếp trong ô vào <p> (giữ căn lề của ô ở đoạn) */
export function cellsToParas(t: HTMLTableElement) {
  for (const r of Array.from(t.rows)) for (const c of Array.from(r.cells)) {
    let p: HTMLElement | null = null;
    for (const n of Array.from(c.childNodes)) {
      if (n.nodeType === 1 && BLOCK.test((n as Element).tagName)) { p = null; continue; }
      if (n.nodeType === 3 && !p && !(n as Text).data.trim()) { n.remove(); continue; }
      if (!p) { p = document.createElement('p'); if (c.style.textAlign) p.style.textAlign = c.style.textAlign; c.insertBefore(p, n); }
      p.appendChild(n);
    }
    if (!c.firstElementChild) c.innerHTML = '<p><br></p>';
    c.style.textAlign = '';
    if (!c.getAttribute('style')) c.removeAttribute('style');
  }
}

/** Đưa bảng vừa chèn về cấu trúc bảng của Word. equal: các cột rộng bằng nhau, cả bảng bằng bề rộng vùng chữ */
export function wordTable(t: HTMLTableElement, o: { equal?: boolean } = {}) {
  t.classList.remove('tbl'); t.classList.add('tb');
  t.dataset.cm = CM; t.style.setProperty('--cm', CM_CSS); t.style.borderCollapse = 'collapse';
  cellsToParas(t);
  for (const c of Array.from(t.querySelectorAll<HTMLElement>(':scope > * > tr > *'))) {
    if (!c.style.borderTopStyle) c.style.border = '0.5pt solid #000000';
    c.style.setProperty('--bfix', '-0.33px'); // viền 0,5 pt vẽ 1 px: bù phần dư để hàng cao đúng như khi mở lại (docx-read)
  }
  if (o.equal) {
    t.querySelector(':scope > colgroup')?.remove();
    t.style.width = '100%'; t.style.tableLayout = 'fixed';
    const ws = gridWidths(t), w = ws.reduce((a, b) => a + b, 0) / ws.length;
    setGrid(t, ws.map(() => w));
  }
}

export type TableLook = 'grid' | 'blue' | 'band';
const HEAD = { blue: '#3C81B5', band: '#0F766E' } as const;
const WHITE = /^(#fff(fff)?|white|rgb\(255, 255, 255\))$/i;
/** Kiểu bảng: màu ghi thẳng vào ô và đoạn (như định dạng thường) nên lưu DOCX vẫn còn màu, mở bằng phần mềm nào cũng thấy */
export function tableLook(t: HTMLTableElement, look: TableLook) {
  t.classList.remove('t-grid', 't-blue', 't-band', 'tbl'); t.classList.add('tb');
  if (!t.dataset.cm) { t.dataset.cm = CM; t.style.setProperty('--cm', CM_CSS); t.style.borderCollapse ||= 'collapse'; }
  cellsToParas(t);
  const rows = Array.from(t.rows).filter((r) => !r.classList.contains('pg-gap'));
  rows.forEach((r, ri) => {
    for (const c of Array.from(r.cells)) {
      const hadBg = !!c.style.backgroundColor;
      c.style.backgroundColor = look !== 'grid' && ri === 0 ? HEAD[look] : look === 'band' && ri % 2 === 0 ? '#E6F4F1' : '';
      const bl = Array.from(c.children).filter((x) => BLOCK.test(x.tagName) && x.tagName !== 'TABLE') as HTMLElement[];
      if (ri === 0 && look !== 'grid') for (const b of bl) { b.style.color = '#FFFFFF'; b.style.fontWeight = '700'; }
      else if (hadBg) for (const b of bl) { // bỏ chữ trắng của hàng tiêu đề cũ (chữ trắng trên nền trắng thì không đọc được)
        for (const x of [b, ...Array.from(b.querySelectorAll<HTMLElement>('[style*="color"]'))]) if (WHITE.test(x.style.color)) x.style.color = '';
      }
    }
  });
}
