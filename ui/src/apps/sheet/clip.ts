/* Bộ nhớ tạm hệ thống cho Sheet: chép vùng ô ra Writer/Word/Excel (HTML có định dạng + chữ cách nhau bằng Tab), nhận vùng ô chép từ
   Excel, Google Sheets, bảng Word và chữ nhiều cột. Chép – dán trong cùng Sheet vẫn dùng bản chép riêng (giữ công thức, nhận xét…). */
import { hexColor, parseClipGrid, type ClipCell, type ClipGrid, type RunCss } from '../../shell/clip-table';
import { parseFlow } from '../../shell/clip-flow';
import { parseEntry } from './entry';
import type { BorderK, Cell, Style } from './model';

const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
/** tên thuộc tính CSS kiểu React → tên CSS; null = không đưa ra bộ nhớ tạm. Nhớ lại vì chép cả trang tính gọi vài triệu lần */
const NAMES = new Map<string, { name: string | null; px: boolean }>();
const cssName = (k: string) => {
  let n = NAMES.get(k);
  if (!n) NAMES.set(k, n = { name: k.startsWith('--') || /^(backgroundImage|overflowWrap|zIndex|left|top)$/.test(k) ? null : k.replace(/[A-Z]/g, (m) => '-' + m.toLowerCase()), px: !/weight|opacity|flex/i.test(k) });
  return n;
};
/** đối tượng CSS của React → chuỗi style (số = px) */
export const cssText = (o: object) => {
  let out = '';
  for (const k of Object.keys(o)) {
    const v = (o as Record<string, unknown>)[k]; if (v === undefined || v === null || v === '') continue;
    const n = cssName(k); if (n.name === null) continue;
    out += `${out ? ';' : ''}${n.name}:${typeof v === 'number' && n.px ? v + 'px' : v}`;
  }
  return out;
};
export interface OutCell { text: string; css: string; rs: number; cs: number; link?: string }
export function clipHtml(cols: number[], rows: { h: number; cells: (OutCell | null)[] }[], font: string, size: number): string {
  const pt = (px: number) => Math.round(px * 75) / 100;
  return `<html><body><!--StartFragment--><table data-po-sheet="1" border="0" cellpadding="0" cellspacing="0" style="border-collapse:collapse;table-layout:fixed;width:${pt(cols.reduce((a, b) => a + b, 0))}pt"><colgroup>${cols.map((w) => `<col style="width:${pt(w)}pt">`).join('')}</colgroup><tbody>`
    + rows.map((r) => `<tr style="height:${pt(r.h)}pt">` + r.cells.map((c) => (c ? `<td${c.rs > 1 ? ` rowspan="${c.rs}"` : ''}${c.cs > 1 ? ` colspan="${c.cs}"` : ''} style="font-family:${esc(font)};font-size:${size}pt;vertical-align:bottom;${esc(c.css)}">${c.link && /^(https?:|mailto:)/i.test(c.link) ? `<a href="${esc(c.link)}">` : ''}${esc(c.text).replace(/\r?\n/g, '<br>')}${c.link && /^(https?:|mailto:)/i.test(c.link) ? '</a>' : ''}</td>` : '')).join('') + '</tr>').join('')
    + '</tbody></table><!--EndFragment--></body></html>';
}
export const clipText = (rows: string[][]) => rows.map((r) => r.map((t) => (/[\t\n"]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t)).join('\t')).join('\r\n');
/** Trên mức này, đường dự phòng navigator.clipboard chỉ ghi chữ thường: trình duyệt phải lọc lại toàn bộ HTML, 200.000 ô đứng gần một phút */
const MAX_ASYNC_HTML = 4e6;
/** Đưa ra bộ nhớ tạm hệ thống; false khi hệ điều hành/trình duyệt không cho. Vùng chép lớn thì truyền hàm dựng dữ liệu: hàm chỉ chạy
    bên trong sự kiện 'copy', vì trình duyệt chỉ cho chép trong vài giây sau thao tác của người dùng, dựng trước là quá hạn trên máy yếu. */
export async function writeClip(src: string | (() => { html: string; text: string }), plain = ''): Promise<boolean> {
  let made: { html: string; text: string } | undefined;
  const data = () => (made ??= typeof src === 'function' ? src() : { html: src, text: plain });
  // sự kiện 'copy' ghi được cả hai dạng, không cần xin quyền; phải có phần tử đang bôi đen
  const keep = document.activeElement as HTMLElement | null;
  const ta = document.createElement('textarea'); ta.value = 'x'; ta.style.cssText = 'position:fixed;left:-99px;top:0;width:1px;height:1px;opacity:0'; document.body.appendChild(ta);
  let done = false;
  const on = (e: ClipboardEvent) => { e.preventDefault(); e.stopImmediatePropagation(); const d = data(); e.clipboardData?.setData('text/html', d.html); e.clipboardData?.setData('text/plain', d.text); done = true; };
  document.addEventListener('copy', on, true);
  try { ta.focus({ preventScroll: true }); ta.select(); document.execCommand('copy'); } catch { /* thử cách dưới */ }
  document.removeEventListener('copy', on, true); ta.remove(); keep?.focus({ preventScroll: true });
  if (done) return true;
  try {
    const { html, text } = data(), plainPart = { 'text/plain': new Blob([text], { type: 'text/plain' }) };
    await navigator.clipboard.write([new ClipboardItem(html.length > MAX_ASYNC_HTML && text ? plainPart : { 'text/html': new Blob([html], { type: 'text/html' }), ...plainPart })]); return true;
  } catch { return false; }
}
export const sameText = (a: string, b: string) => a.replace(/\r\n?/g, '\n').replace(/\n+$/, '') === b.replace(/\r\n?/g, '\n').replace(/\n+$/, '');

/** chữ nhiều cột (Tab) có dấu nháy kép quanh ô nhiều dòng như Excel */
export function parseTsv(tx: string): string[][] {
  const s = tx.replace(/\r\n?/g, '\n'), out: string[][] = [[]]; let i = 0, cell = '';
  while (i < s.length) {
    if (!cell && s[i] === '"') {
      let j = i + 1, q = ''; for (; j < s.length; j++) { if (s[j] === '"') { if (s[j + 1] === '"') { q += '"'; j++; } else break; } else q += s[j]; }
      if (j < s.length && (j + 1 === s.length || s[j + 1] === '\t' || s[j + 1] === '\n')) { cell = q; i = j + 1; if (i >= s.length) break; if (s[i] === '\t') { out[out.length - 1].push(cell); } else { out[out.length - 1].push(cell); out.push([]); } cell = ''; i++; continue; }
    }
    const ch = s[i++];
    if (ch === '\t') { out[out.length - 1].push(cell); cell = ''; } else if (ch === '\n') { out[out.length - 1].push(cell); cell = ''; out.push([]); } else cell += ch;
  }
  out[out.length - 1].push(cell);
  while (out.length > 1 && out[out.length - 1].every((x) => !x)) out.pop();
  return out;
}
const BK = (w: number, s: string): BorderK => (s === 'double' ? 'double' : s === 'dotted' ? 'dotted' : s === 'dashed' ? (w >= 1 ? 'mediumDashed' : 'dashed') : w >= 1.4 ? 'thick' : w >= 0.9 ? 'medium' : 'thin');
function styleOf(c: ClipCell, dfont: { name: string; size: number }, wrap: boolean): Style {
  const s: Style = {}, f: RunCss = c.runs.find((r) => r.t.trim())?.css ?? {}, all = (p: (x: RunCss) => boolean) => c.runs.length > 0 && c.runs.every((r) => !r.t.trim() || p(r.css));
  if (all((x) => !!x.b)) s.b = true; if (all((x) => !!x.i)) s.i = true; if (all((x) => !!x.u)) s.u = true; if (all((x) => !!x.strike)) s.strike = true;
  if (f.font && f.font !== dfont.name) s.font = f.font; if (f.size && Math.abs(f.size - dfont.size) > 0.01) s.size = Math.round(f.size * 10) / 10;
  const co = hexColor(f.color); if (co && co !== '#000000') s.color = co; if (c.bg && c.bg !== '#FFFFFF') s.fill = c.bg;
  if (c.valign && c.valign !== 'bottom') s.valign = c.valign as Style['valign'];
  if (c.nowrap === false || (wrap && c.nowrap !== true) || c.runs.some((r) => r.t === '\n')) s.wrap = true; if (c.indent) s.indent = c.indent;
  for (const [k, a, b] of [['t', 'bt', 'btC'], ['b', 'bb', 'bbC'], ['l', 'bl', 'blC'], ['r', 'br', 'brC']] as const) { const e = c.bd[k]; if (e) { s[a] = BK(e.w, e.s); if (e.c !== '#000000') s[b] = e.c; } }
  return s;
}
export interface InClip { cells: (Cell | undefined)[][]; merges: { r0: number; c0: number; r1: number; c1: number }[]; /** bề rộng cột nguồn (px), khi nơi chép có ghi */ colW?: (number | undefined)[] }
/** Vùng ô từ chương trình khác → ô của Sheet: số, ngày, phần trăm hiểu như khi gõ vào ô (kiểu Việt Nam) */
export function readClip(html: string, text: string, dfont: { name: string; size: number }): InClip | null {
  let g = /<t[dr]\b/i.test(html) ? parseClipGrid(html) : null;
  // bảng chép lẫn đoạn văn hoặc nhiều bảng (Word, Writer, trang web): như Excel – mỗi đoạn một hàng, bảng trải thành các hàng theo thứ tự
  if (g && !/urn:schemas-microsoft-com:office:excel|google-sheets-html-origin|data-po-sheet/i.test(html)) {
    const flow = parseFlow(html).filter((x) => x.k !== 'img' && x.k !== 'chart');
    if (flow.length > 1) {
      const all: ClipGrid = { nr: 0, nc: 1, cols: [], rows: [], cells: [] };
      for (const x of flow) {
        if (x.k === 'p') { all.cells.push({ r: all.nr++, c: 0, rs: 1, cs: 1, nowrap: true, bd: {}, runs: x.runs.map((r) => (r.t === '\n' ? { ...r, t: ' ' } : r)) }); continue; }
        if (x.k !== 'table') continue;
        all.cells.push(...x.grid.cells.map((c) => ({ ...c, r: c.r + all.nr }))); all.nr += x.grid.nr; all.nc = Math.max(all.nc, x.grid.nc);
      }
      g = all;
    }
  }
  const val = (t: string, fmt?: string): { v: string; fmt?: string } => {
    if (fmt === '@') return { v: t, fmt: 'text' };
    if (/^[=+@]/.test(t) && !/^\+?[\d.,]+$/.test(t)) return { v: t.startsWith('=') ? "'" + t : t }; // chữ, không chạy như công thức
    const e = parseEntry(t); return { v: e.v, fmt: e.fmt };
  };
  // bảng chép từ Word, Writer, trang web: chữ dài xuống dòng trong ô; vùng ô chép từ Excel, Google Sheets, Sheet thì theo đúng ô gốc
  const wrap = !/urn:schemas-microsoft-com:office:excel|google-sheets-html-origin|data-po-sheet/i.test(html);
  if (g) {
    const cells: (Cell | undefined)[][] = Array.from({ length: g.nr }, () => Array<Cell | undefined>(g.nc).fill(undefined)), merges: InClip['merges'] = [];
    for (const c of g.cells) {
      const t = c.runs.map((r) => r.t).join('').replace(/\u00a0/g, ' '), e = val(t, c.fmt), s = styleOf(c, dfont, wrap && t.length > 0);
      if (e.fmt) s.fmt = e.fmt;
      const num = e.v !== '' && !isNaN(Number(e.v)); if (c.align && !(num ? c.align === 'right' : c.align === 'left')) s.align = c.align as Style['align'];
      const href = c.runs.find((r) => r.href)?.href;
      const box = { r0: c.r, c0: c.c, r1: c.r + c.rs - 1, c1: c.c + c.cs - 1 };
      for (let r = box.r0; r <= box.r1; r++) for (let k = box.c0; k <= box.c1; k++) cells[r][k] = r === c.r && k === c.c ? { v: e.v, ...(Object.keys(s).length ? { s } : {}), ...(href ? { link: href } : {}) } : { v: '', ...(Object.keys(s).length ? { s: { ...s } } : {}) };
      if (c.rs > 1 || c.cs > 1) merges.push(box);
    }
    return { cells, merges, ...(g.cols.some((w) => w > 0) ? { colW: g.cols.map((w) => (w > 0 ? Math.round(w * 4 / 3) : undefined)) } : {}) };
  }
  if (!text) return null;
  const rows = parseTsv(text), nc = Math.max(...rows.map((r) => r.length));
  return { merges: [], cells: rows.map((r) => Array.from({ length: nc }, (_, i) => { const t = r[i] ?? '', e = val(t), s: Style = { ...(e.fmt ? { fmt: e.fmt } : {}), ...(t.includes('\n') ? { wrap: true } : {}) }; return { v: e.v, ...(Object.keys(s).length ? { s } : {}) }; })) };
}
