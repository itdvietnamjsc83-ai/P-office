/* Công thức của vùng ô chép từ Excel. Bộ nhớ tạm dạng HTML, chữ chỉ có kết quả; Excel còn gửi kèm dạng "XML Spreadsheet" có công thức
   viết theo R1C1. Vỏ ứng dụng đọc dạng này (clipboard_sheet), ở đây đổi thành công thức A1 đặt tại gốc giả OUT_AT của vùng chép. */
import { colName } from '../formula';
import { OUT_AT, type Clip } from './paste';

/** công thức R1C1 của ô (r, c) → A1; trỏ sang trang khác, sổ khác thì không dùng được ở đây: trả null */
export function fromR1C1(f: string, r: number, c: number): string | null {
  let out = '';
  for (const part of f.split(/("(?:[^"]|"")*")/)) {
    if (part.startsWith('"')) { out += part; continue; }
    if (/!/.test(part)) return null;
    const ax = (s: string | undefined, at: number) => (s === undefined || s === '' ? { n: at, abs: false } : s.startsWith('[') ? { n: at + Number(s.slice(1, -1)), abs: false } : { n: Number(s) - 1, abs: true });
    const R = (s: string | undefined) => { const x = ax(s, r); return (x.abs ? '$' : '') + (x.n + 1); }, C = (s: string | undefined) => { const x = ax(s, c); return (x.abs ? '$' : '') + colName(x.n); };
    out += part.replace(/(?<![\w.À-ỹ])(?:R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?|C(\[-?\d+\]|\d+)(?::C(\[-?\d+\]|\d+)?)?|R(\[-?\d+\]|\d+)(?::R(\[-?\d+\]|\d+)?)?)(?![\w.(À-ỹ])/g, (m, rr, cc, c1, c2, r1, r2) => {
      if (/^R(\[|\d|C)/.test(m) && m.includes('C')) return C(cc) + R(rr);
      if (m.startsWith('C')) return `${C(c1)}:${C(m.includes(':') ? c2 : c1)}`;
      return `${R(r1)}:${R(m.includes(':') ? r2 : r1)}`;
    });
  }
  return out;
}
/** bản chép c thêm công thức lấy từ XML Spreadsheet; không khớp cỡ vùng (đã chép nội dung khác) hoặc không có công thức nào: null */
export function withFormulas(c: Clip, xml: string): Clip | null {
  const d = new DOMParser().parseFromString(xml.replace(/\0+$/, ''), 'text/xml'), T = Array.from(d.getElementsByTagNameNS('*', 'Table'))[0]; if (!T) return null;
  const NS = 'urn:schemas-microsoft-com:office:spreadsheet', at = (e: Element, n: string) => e.getAttributeNS(NS, n) ?? '', kids = (e: Element, n: string) => Array.from(e.children).filter((x) => x.localName === n);
  const H = c.cells.length, W = c.cells[0]?.length ?? 0, f = new Map<string, string>(); let r = -1, rows = 0, cols = 0;
  for (const R of kids(T, 'Row')) {
    r = Number(at(R, 'Index')) ? Number(at(R, 'Index')) - 1 : r + 1; let k = -1;
    for (const x of kids(R, 'Cell')) {
      k = Number(at(x, 'Index')) ? Number(at(x, 'Index')) - 1 : k + 1; rows = Math.max(rows, r + 1); cols = Math.max(cols, k + 1);
      const v = at(x, 'Formula'), y = v && fromR1C1(v, OUT_AT[0] + r, OUT_AT[1] + k); if (y) f.set(r + ',' + k, y);
      k += Number(at(x, 'MergeAcross')) || 0;
    }
  }
  if (!f.size || rows > H || cols > W) return null;
  return { ...c, cells: c.cells.map((q, i) => q.map((x, j) => { const y = f.get(i + ',' + j); return y && x ? { ...x, v: y } : x; })) };
}
