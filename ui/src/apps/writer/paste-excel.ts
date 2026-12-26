/* Dán bảng ô chép từ Excel, Google Sheets, Sheet của P.Office vào Writer như Word "Giữ định dạng nguồn": thành bảng Word thật, giữ màu nền,
   viền, phông, cỡ, màu chữ, căn lề, ô gộp, độ rộng cột; bảng rộng hơn vùng chữ thì thu các cột cho vừa trang. */
import { fitNowrap, parseClipGrid, type ClipGrid, type RunCss } from '../../shell/clip-table';
import { lhCss } from './lineh';
import { wordTable } from './new-table';

const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const r2 = (v: number) => Math.round(v * 100) / 100;
function runHtml(t: string, s: RunCss, href?: string): string {
  let h = esc(t).replace(/ {2,}/g, (x) => '&nbsp;'.repeat(x.length - 1) + ' ').replace(/\n/g, '<br>');
  if (s.va) h = `<${s.va}>${h}</${s.va}>`;
  if (s.strike) h = `<s>${h}</s>`; if (s.u) h = `<u>${h}</u>`; if (s.i) h = `<i>${h}</i>`; if (s.b) h = `<b>${h}</b>`;
  if (href) h = `<a href="${esc(href)}">${h}</a>`;
  const css = [s.font ? `font-family:'${s.font.replace(/['"\\;<>]/g, '')}'` : '', s.size ? `font-size:${r2(s.size)}pt` : '', s.color && s.color !== '#000000' ? `color:${s.color}` : ''].filter(Boolean).join(';');
  return css ? `<span style="${css}">${h}</span>` : h;
}
/** lưới ô → bảng Writer; avail = bề rộng chỗ đặt (px). null khi chỉ có một ô (Word dán thành chữ) */
export function gridTable(g: ClipGrid, avail: number): HTMLTableElement {
  const t = document.createElement('table'); const body = t.createTBody();
  const P = `margin-top:0pt;margin-bottom:0pt;margin-left:0pt;margin-right:0pt;text-indent:0pt;line-height:${lhCss(1)}`;
  const by: ClipGrid['cells'][] = Array.from({ length: g.nr }, () => []); g.cells.forEach((c) => by[c.r].push(c));
  by.forEach((cs, r) => {
    const tr = body.insertRow();
    for (const c of cs.sort((a, b) => a.c - b.c)) {
      const td = tr.insertCell(); if (c.cs > 1) td.colSpan = c.cs; if (c.rs > 1) td.rowSpan = c.rs;
      for (const [k, n] of [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']] as const) { const b = c.bd[k]; td.style.setProperty('border-' + n, b ? `${b.w}pt ${b.s} ${b.c}` : 'none'); }
      if (c.bg) td.style.backgroundColor = c.bg;
      td.style.verticalAlign = c.valign ?? 'bottom';
      const h = g.rows[r] ?? 0; if (h > 22 && c.rs === 1) td.style.height = r2(h) + 'pt'; // hàng cao hơn mức mặc định của Excel
      const al = c.align && c.align !== 'left' ? `;text-align:${c.align}` : ';text-align:left';
      // Alt+Enter trong ô: mỗi dòng một đoạn như Word
      const lines: string[] = ['']; const f0 = c.runs[0]?.css ?? {};
      for (const q of c.runs) { if (q.t === '\n') lines.push(''); else lines[lines.length - 1] += runHtml(q.t, q.css, q.href); }
      const base = [f0.font ? `;font-family:'${f0.font.replace(/['"\\;<>]/g, '')}'` : '', f0.size ? `;font-size:${r2(f0.size)}pt` : ''].join('');
      td.innerHTML = lines.map((x) => `<p style="${P}${al}${c.indent ? `;margin-left:${r2(c.indent * 7)}pt` : ''}${x ? '' : base}">${x || '<br>'}</p>`).join('');
    }
  });
  const known = g.cols.filter((w) => w > 0), def = known.length ? known.reduce((a, b) => a + b, 0) / known.length : 48;
  let ws = g.cols.map((w) => (w > 0 ? w : def)); while (ws.length < g.nc) ws.push(def);
  // Lề ô của Word (5,4 pt mỗi bên) rộng hơn của Excel: cột sát chữ (STT, Mã…) nới cho vừa chữ dài nhất, không thì chữ gãy giữa chừng
  const cx = document.createElement('canvas').getContext('2d'); const mins = ws.map(() => 0);
  if (cx) for (const c of g.cells) if (c.cs === 1) for (const q of c.runs) for (const w of q.t.split(/[\s-]+/)) if (w) { cx.font = `${q.css.i ? 'italic ' : ''}${q.css.b ? '700' : '400'} ${q.css.size ?? 11}pt '${(q.css.font ?? 'Calibri').replace(/['"\\]/g, '')}'`; mins[c.c] = Math.max(mins[c.c], cx.measureText(w).width * 0.75 + 12); }
  ws = ws.map((w, i) => Math.max(w, Math.min(mins[i] ?? 0, w * 2.5)));
  ws = fitNowrap(g, ws, 12, avail * 0.75);
  const sum = ws.reduce((a, b) => a + b, 0), max = avail * 0.75; if (max > 40 && sum > max) { const lo = ws.map((w, i) => Math.min(w, mins[i] ?? 0)), L = lo.reduce((a, b) => a + b, 0); ws = L < max ? ws.map((w, i) => lo[i] + ((w - lo[i]) * (max - L)) / Math.max(1e-6, sum - L)) : ws.map((w) => (w * max) / sum); }
  wordTable(t); t.style.tableLayout = 'fixed'; t.style.width = r2(ws.reduce((a, b) => a + b, 0)) + 'pt';
  const cg = document.createElement('colgroup'); ws.forEach((w) => { const c = document.createElement('col'); c.style.width = r2(w) + 'pt'; cg.appendChild(c); }); t.prepend(cg);
  // hàng cao hơn mức mặc định của Excel: chiều cao tối thiểu cộng bề dày viền như khi đọc từ tệp (docx-read)
  by.forEach((cs, r) => {
    const h = g.rows[r] ?? 0; if (h <= 22) return;
    const bw = (Math.max(0, ...cs.filter((c) => c.rs === 1).map((c) => c.bd.b?.w ?? 0)) + (r ? 0 : Math.max(0, ...cs.map((c) => c.bd.t?.w ?? 0)))) * 4 / 3, tr = t.rows[r];
    tr.dataset.hmin = (h * 4 / 3 + bw).toFixed(2); tr.dataset.hbw = bw.toFixed(2); tr.style.height = `calc(${r2(h)}pt + ${bw.toFixed(3)}px)`;
  });
  g.cells.forEach((c) => { const td = Array.from(t.rows[c.r]?.cells ?? []).find((_x, i) => by[c.r][i] === c); if (td) td.style.width = r2(ws.slice(c.c, c.c + c.cs).reduce((a, b) => a + b, 0)) + 'pt'; });
  t.querySelectorAll<HTMLElement>('td').forEach((c) => { if (!/0\.5pt/.test(c.style.borderTop + c.style.borderBottom)) c.style.removeProperty('--bfix'); });
  return t;
}
/** HTML ở bộ nhớ tạm là vùng ô bảng tính → bảng, hoặc chữ của ô khi chỉ chép một ô; null = không phải bảng tính */
export function sheetPaste(html: string, avail: number): { table: HTMLTableElement } | { inline: string } | null {
  const g = parseClipGrid(html); if (!g) return null;
  if (g.cells.length === 1) return { inline: g.cells[0].runs.map((q) => runHtml(q.t, q.css, q.href)).join('') };
  return { table: gridTable(g, avail) };
}
