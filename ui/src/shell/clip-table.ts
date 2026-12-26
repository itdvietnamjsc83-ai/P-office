/* Bảng ô chép từ Excel (và Google Sheets, LibreOffice Calc, Sheet của P.Office) qua bộ nhớ tạm: đọc HTML về một lưới ô chung.
   Excel để định dạng ở <style> (lớp .xl65, .font5) chứ không ở từng ô, và đánh dấu phần đã chép (StartFragment) BÊN TRONG <table> –
   cắt theo dấu đó rồi đưa vào trang thì mất cả bảng lẫn định dạng. Writer (writer/paste-excel.ts) và Sheet (sheet/clip.ts) cùng dùng. */
export type Side = { w: number; s: string; c: string }; // bề dày (pt), nét CSS, màu
export type RunCss = { font?: string; size?: number; b?: boolean; i?: boolean; u?: string; strike?: boolean; color?: string; va?: 'sup' | 'sub' };
export interface ClipCell {
  r: number; c: number; rs: number; cs: number;
  runs: { t: string; css: RunCss; href?: string }[];
  align?: string; valign?: string; bg?: string; nowrap?: boolean; rot?: number; indent?: number;
  bd: Partial<Record<'t' | 'r' | 'b' | 'l', Side>>;
  /** mã định dạng số của Excel (mso-number-format) */ fmt?: string;
  /** công thức và giá trị thô do Sheet của P.Office ghi kèm */ raw?: string;
}
export interface ClipGrid { nr: number; nc: number; cols: number[]; rows: number[]; cells: ClipCell[] } // cols, rows: pt (0 = không ghi)

export const isSheetHtml = (h: string) => /urn:schemas-microsoft-com:office:excel|<meta[^>]+content=["']?(Microsoft )?Excel|class=["']?xl\d+|google-sheets-html-origin|data-sheets-|data-po-sheet|<meta[^>]+LibreOffice/i.test(h) && /<t[dr]\b/i.test(h);

export const len = (v: string | null | undefined): number | undefined => {
  const m = /^\s*(-?[\d.]+)\s*(pt|px|in|cm|mm|em)?/.exec(v ?? ''); if (!m) return undefined;
  const n = +m[1]; return m[2] === 'pt' ? n : m[2] === 'in' ? n * 72 : m[2] === 'cm' ? n * 72 / 2.54 : m[2] === 'mm' ? n * 7.2 / 2.54 : m[2] === 'em' ? n * 12 : n * 0.75;
};
export const decls = (s: string): [string, string][] => {
  const o: [string, string][] = []; const re = /([\w-]+)\s*:\s*((?:"[^"]*"|'[^']*'|[^;"'])*)/g; let m: RegExpExecArray | null;
  while ((m = re.exec(s))) o.push([m[1].toLowerCase(), m[2].trim()]);
  return o;
};
/** màu CSS → #RRGGBB (undefined = không màu/tự động) */
export function hexColor(v: string | undefined): string | undefined {
  if (!v || /^(none|transparent|auto|inherit|initial)$/i.test(v)) return undefined;
  if (/^windowtext$/i.test(v)) return '#000000'; if (/^window$/i.test(v)) return '#FFFFFF';
  const h = /^#([\da-f]{3}|[\da-f]{6})$/i.exec(v); if (h) return '#' + (h[1].length === 3 ? h[1].replace(/./g, '$&$&') : h[1]).toUpperCase();
  const p = document.createElement('i'); p.style.color = v; const m = /rgba?\((\d+), (\d+), (\d+)(?:, ([\d.]+))?\)/.exec(p.style.color);
  if (m) return m[4] === '0' ? undefined : '#' + [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase();
  if (!p.style.color) return undefined;
  const x = document.createElement('canvas').getContext('2d'); if (!x) return undefined; x.fillStyle = p.style.color; return /^#/.test(String(x.fillStyle)) ? String(x.fillStyle).toUpperCase() : undefined;
}
const NAMED_W: Record<string, number> = { thin: 0.5, medium: 1, thick: 1.5 };
const side = (v: string): Side | null => {
  if (/^\s*(none\b|hidden\b|0(?:px|pt)?(?![.\d\w]))|\b(none|hidden)\b/i.test(v) || !v.trim()) return null;
  const st = /\b(solid|dashed|dotted|double|hairline|dot-dash|dot-dot-dash|dash-dot|dash-dot-dot|dot-dash-slanted)\b/i.exec(v)?.[1].toLowerCase() ?? 'solid';
  const rest = v.replace(st, ' '), w = /(?:^|\s)([\d.]+(?:pt|px)?|thin|medium|thick)(?=\s|$)/i.exec(rest)?.[1] ?? '';
  const c = hexColor(rest.replace(w, ' ').trim()) ?? '#000000';
  const pt = NAMED_W[w.toLowerCase()] ?? (/px$/.test(w) ? Math.max(0.5, Math.round(parseFloat(w)) * 0.5) : len(w) ?? 0.5);
  if (!pt) return null;
  return { w: pt, s: st === 'hairline' ? 'dotted' : /dash|dot-/.test(st) ? 'dashed' : st, c };
};
export type Sheet = Map<string, [string, string][]>;
export function readStyles(doc: Document): Sheet {
  const m: Sheet = new Map();
  doc.querySelectorAll('style').forEach((st) => {
    const tx = (st.textContent ?? '').replace(/<!--|-->/g, ' ').replace(/\/\*[\s\S]*?\*\//g, ' ');
    const re = /([^{}]+)\{((?:"[^"]*"|[^}"])*)\}/g; let x: RegExpExecArray | null;
    while ((x = re.exec(tx))) for (const s of x[1].split(',')) { const k = s.trim().toLowerCase(); if (k) m.set(k, [...(m.get(k) ?? []), ...decls(x[2])]); }
  });
  return m;
}
export function runCss(ds: [string, string][], base: RunCss): RunCss {
  const o = { ...base };
  for (const [k, v] of ds) {
    if (k === 'font-family') o.font = v.split(',')[0].replace(/["']/g, '').trim() || o.font;
    else if (k === 'font-size') o.size = len(v) ?? o.size;
    else if (k === 'font-weight') o.b = v === 'bold' || +v >= 600;
    else if (k === 'font-style') o.i = /italic|oblique/.test(v);
    else if (k === 'text-decoration' || k === 'text-decoration-line') { o.u = /underline/.test(v) ? 'single' : undefined; o.strike = /line-through/.test(v); }
    else if (k === 'text-underline-style' && o.u) o.u = v;
    else if (k === 'color') o.color = hexColor(v);
    else if (k === 'vertical-align' && /^(super|sub)$/.test(v)) o.va = v === 'super' ? 'sup' : 'sub';
  }
  return o;
}

export function parseClipGrid(html: string | HTMLTableElement, styles?: Sheet): ClipGrid | null {
  if (typeof html !== 'string') return gridOf(html, styles ?? new Map());
  let h = html;
  if (!/<table/i.test(h) && /<tr\b/i.test(h)) h = '<table>' + h.replace(/^[\s\S]*?(?=<(col|tr)\b)/i, '') + '</table>'; // chỉ còn phần giữa hai dấu StartFragment/EndFragment
  const doc = new DOMParser().parseFromString(h, 'text/html');
  const t = doc.querySelector('table'); if (!t) return null;
  return gridOf(t, readStyles(doc));
}
/** khai báo CSS của một phần tử: theo thẻ, lớp, rồi style ghi thẳng */
export const declsOf = (css: Sheet, e: Element, tag = e.tagName.toLowerCase()): [string, string][] => [...(css.get(tag) ?? []), ...Array.from(e.classList).flatMap((c) => [...(css.get('.' + c.toLowerCase()) ?? []), ...(css.get(`${tag}.${c.toLowerCase()}`) ?? [])]), ...decls(e.getAttribute('style') ?? '')];
function gridOf(t: HTMLTableElement, css: Sheet): ClipGrid | null {
  const of = (e: Element, tag?: string) => declsOf(css, e, tag);
  const last = (ds: [string, string][], k: string) => { let v: string | undefined; for (const d of ds) if (d[0] === k) v = d[1]; return v; };
  const hid = (e: Element) => last(of(e), 'display') === 'none';
  const cols: number[] = [], colHid: boolean[] = [];
  t.querySelectorAll(':scope > colgroup > col, :scope > col').forEach((c) => {
    const n = +(c.getAttribute('span') ?? 1) || 1, w = len(last(decls(c.getAttribute('style') ?? ''), 'width')) ?? (+(c.getAttribute('width') ?? 0) || 0) * 0.75;
    for (let i = 0; i < n && cols.length < 1000; i++) { cols.push(w); colHid.push(hid(c) || (c.hasAttribute('width') && c.getAttribute('width') === '0')); }
  });
  const raw: ClipCell[] = [], rows: number[] = [], rowHid: boolean[] = [], busy: boolean[][] = [];
  t.querySelectorAll('.pg-gap').forEach((e) => e.remove()); // khoảng chia trang của Writer, không phải nội dung
  Array.from(t.rows).forEach((tr, r) => {
    const rs0 = of(tr); rowHid[r] = last(rs0, 'display') === 'none'; rows[r] = len(last(decls(tr.getAttribute('style') ?? ''), 'height')) ?? (+(tr.getAttribute('height') ?? 0) || 0) * 0.75;
    let c = 0;
    for (const td of Array.from(tr.cells)) {
      while (busy[r]?.[c]) c++;
      const cs = Math.max(1, td.colSpan), rs = Math.max(1, Math.min(td.rowSpan || 1, t.rows.length - r)), ds = of(td, 'td');
      for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) (busy[r + i] ??= [])[c + j] = true;
      const x: ClipCell = { r, c, rs, cs, runs: [], bd: {} }, lh: Record<string, Record<string, string>> = {};
      for (const [k, v] of ds) {
        const m = /^border(?:-(top|right|bottom|left))?$/.exec(k);
        if (m) { const s = side(v); for (const e of m[1] ? [m[1][0]] : ['t', 'r', 'b', 'l']) { if (s) x.bd[e as 't'] = s; else delete x.bd[e as 't']; } continue; }
        // viền viết tách (border-width / border-style / border-color, một đến bốn giá trị) – trình duyệt ghi khi chép bảng từ Writer, trang web
        const m2 = /^border-(?:(top|right|bottom|left)-)?(width|style|color)$/.exec(k);
        if (m2) {
          const p = v.match(/[a-z-]+\([^)]*\)|[^\s]+/gi) ?? [], q = [p[0], p[1] ?? p[0], p[2] ?? p[0], p[3] ?? p[1] ?? p[0]];
          (m2[1] ? [m2[1][0]] : ['t', 'r', 'b', 'l']).forEach((e, i) => { (lh[e] ??= {})[m2[2]] = (m2[1] ? v : q[i]) ?? ''; if (lh[e].style) { const s = side(`${lh[e].width ?? 'medium'} ${lh[e].style} ${lh[e].color && lh[e].color !== 'currentcolor' ? lh[e].color : ''}`); if (s) x.bd[e as 't'] = s; else delete x.bd[e as 't']; } });
          continue;
        }
        if (k === 'background' || k === 'background-color') x.bg = hexColor(v.split(/\s+(?![^(]*\))/)[0]) ?? undefined;
        else if (k === 'text-align') x.align = /^(left|right|center|justify)$/.test(v) ? v : /center/.test(v) ? 'center' : undefined;
        else if (k === 'vertical-align') x.valign = /^(top|middle|bottom)$/.test(v) ? v : x.valign;
        else if (k === 'white-space') x.nowrap = v === 'nowrap';
        else if (k === 'mso-rotate') x.rot = parseFloat(v) || undefined;
        else if (k === 'mso-char-indent-count') x.indent = parseFloat(v) || undefined;
        else if (k === 'mso-number-format') x.fmt = v.replace(/^["']|["']$/g, '').replace(/\\([^\w])/g, '$1');
      }
      if (td.getAttribute('bgcolor') && !x.bg) x.bg = hexColor(td.getAttribute('bgcolor')!);
      const al = td.getAttribute('align'); if (al && !x.align && /^(left|right|center|justify)$/i.test(al)) x.align = al.toLowerCase();
      const va = td.getAttribute('valign'); if (va && !x.valign && /^(top|middle|bottom)$/i.test(va)) x.valign = va.toLowerCase();
      const f = td.getAttribute('data-po-v'); if (f !== null) x.raw = f;
      const walk = (n: Node, st: RunCss, href?: string) => {
        if (n.nodeType === 3) { const tx = (n as Text).data.replace(/[ \t\r\n]+/g, ' '); if (tx) x.runs.push({ t: tx, css: st, href }); return; }
        if (n.nodeType !== 1) return;
        const e = n as HTMLElement, tg = e.tagName;
        if (/^(STYLE|SCRIPT|IMG|SVG|OBJECT|TEMPLATE)$/i.test(tg)) return;
        if (tg === 'BR') { x.runs.push({ t: '\n', css: st }); return; }
        if (/^(DIV|P)$/.test(tg) && x.runs.length && x.runs[x.runs.length - 1].t !== '\n') x.runs.push({ t: '\n', css: st });
        let s2 = runCss(of(e), st);
        if (/^(B|STRONG)$/.test(tg)) s2.b = true; if (/^(I|EM)$/.test(tg)) s2.i = true; if (tg === 'U') s2.u = 'single'; if (/^(S|STRIKE|DEL)$/.test(tg)) s2.strike = true;
        if (tg === 'SUP') s2 = { ...s2, va: 'sup' }; if (tg === 'SUB') s2 = { ...s2, va: 'sub' };
        if (tg === 'FONT') { const fa = e.getAttribute('face'), co = e.getAttribute('color'); if (fa) s2.font = fa.split(',')[0]; if (co) s2.color = hexColor(co); }
        const u = tg === 'A' ? e.getAttribute('href') ?? '' : ''; const ok = /^(https?:|mailto:)/i.test(u) ? u : href;
        for (const k of Array.from(e.childNodes)) walk(k, s2, ok);
      };
      // bảng của Word, Writer: căn lề ghi ở đoạn trong ô
      if (!x.align) { const p = td.querySelector('p, div, h1, h2, h3, h4, h5, h6'), a = p && (last(of(p), 'text-align') ?? p.getAttribute('align') ?? ''); if (a && /^(left|right|center|justify)$/i.test(a)) x.align = a.toLowerCase(); }
      const st0 = runCss(ds, {}); for (const k of Array.from(td.childNodes)) walk(k, st0);
      // dấu cách đầu/cuối dòng chỉ là chỗ xuống dòng của mã HTML hoặc khoảng đệm của mã số kế toán
      const R = x.runs; const edge = (i: number, re: RegExp) => { if (R[i]) R[i].t = R[i].t === '\n' ? '\n' : R[i].t.replace(re, ''); };
      R.forEach((q, i) => { if (q.t === '\n') { edge(i - 1, / +$/); edge(i + 1, /^ +/); } });
      edge(0, /^[ \u00a0]+/); edge(R.length - 1, /[ \u00a0]+$/); x.runs = R.filter((q) => q.t);
      if (!x.runs.length) x.runs = [];
      raw.push(x); c += cs;
    }
  });
  if (!raw.length) return null;
  // bỏ hàng, cột ẩn (Excel ghi display:none) và cột đệm
  const nc0 = Math.max(...raw.map((x) => x.c + x.cs)), nr0 = rows.length;
  const cm: number[] = [], rm: number[] = []; let n = 0;
  for (let i = 0; i <= nc0; i++) { cm[i] = n; if (i < nc0 && !colHid[i]) n++; } const nc = n; n = 0;
  for (let i = 0; i <= nr0; i++) { rm[i] = n; if (i < nr0 && !rowHid[i]) n++; } const nr = n;
  if (!nr || !nc) return null;
  const cells = raw.map((x) => ({ ...x, r: rm[x.r], c: cm[x.c], rs: rm[Math.min(nr0, x.r + x.rs)] - rm[x.r], cs: cm[Math.min(nc0, x.c + x.cs)] - cm[x.c] })).filter((x) => x.rs > 0 && x.cs > 0);
  return { nr, nc, cols: Array.from({ length: nc0 }, (_, i) => cols[i] ?? 0).filter((_, i) => !colHid[i]), rows: rows.filter((_, i) => !rowHid[i]), cells };
}

/** Bề rộng (pt) để chữ trong các ô không xuống dòng của Excel vẫn nằm trên một dòng khi sang Writer, Slide (lề ô rộng hơn); chữ dài tràn sang ô bên thì bỏ qua */
export function fitNowrap(g: ClipGrid, ws: number[], pad: number, max: number): number[] {
  const cx = document.createElement('canvas').getContext('2d'); if (!cx) return ws;
  const need = ws.slice();
  for (const c of g.cells) {
    if (c.cs !== 1 || c.nowrap === false || (c.nowrap === undefined && !c.runs.length) || c.runs.some((r) => r.t === '\n')) continue;
    let w = pad; for (const q of c.runs) { cx.font = `${q.css.i ? 'italic ' : ''}${q.css.b ? '700' : '400'} ${q.css.size ?? 11}pt '${(q.css.font ?? 'Calibri').replace(/['"\\]/g, '')}'`; w += cx.measureText(q.t).width * 0.75; }
    if (w > need[c.c] && w <= ws[c.c] + pad + 4) need[c.c] = w;
  }
  return need.reduce((a, b) => a + b, 0) <= max ? need : ws;
}
