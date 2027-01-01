/* Nội dung hỗn hợp ở bộ nhớ tạm (đoạn văn, danh sách, bảng, ảnh chép từ Word, Writer, trang web) → dãy khối theo thứ tự.
   Slide dựng thành hộp văn bản, bảng, ảnh; Sheet trải thành các hàng. */
import type { ChartSpec } from '../apps/writer/chart';
import { specOf } from './chart-clip';
import { declsOf, len, parseClipGrid, readStyles, runCss, type ClipGrid, type RunCss } from './clip-table';

export interface FlowRun { t: string; css: RunCss; href?: string }
export type FlowItem =
  | { k: 'p'; runs: FlowRun[]; align?: string; /** mục danh sách: cấp (0…), có số hay không, số thứ tự */ li?: { lvl: number; num: boolean; n: number } }
  | { k: 'table'; grid: ClipGrid }
  | { k: 'img'; src: string; w: number; h: number } // px
  | { k: 'chart'; spec: ChartSpec };

const BLOCK = 'p,h1,h2,h3,h4,h5,h6,li,ul,ol,div,table,blockquote,pre,section,article,body';
const HSIZE: Record<string, number> = { H1: 24, H2: 18, H3: 14, H4: 12 };
export function parseFlow(html: string): FlowItem[] {
  const doc = new DOMParser().parseFromString(html, 'text/html'), css = readStyles(doc), out: FlowItem[] = [];
  doc.querySelectorAll('.pg-gap, .obj-layer, .ln-layer, script, style, title, meta').forEach((x) => x.remove());
  let cur: Extract<FlowItem, { k: 'p' }> | null = null;
  const flush = () => {
    if (!cur) return;
    const R = cur.runs; if (R.length) { R[0].t = R[0].t.replace(/^ +/, ''); R[R.length - 1].t = R[R.length - 1].t.replace(/ +$/, ''); }
    cur.runs = R.filter((r) => r.t); out.push(cur); cur = null;
  };
  const styled = (e: Element, st: RunCss): RunCss => {
    const s: RunCss = runCss(declsOf(css, e), HSIZE[e.tagName] ? { ...st, b: true, size: HSIZE[e.tagName] } : st), t = e.tagName;
    if (/^(B|STRONG)$/.test(t)) s.b = true; if (/^(I|EM)$/.test(t)) s.i = true; if (/^(U|INS)$/.test(t)) s.u = 'single'; if (/^(S|STRIKE|DEL)$/.test(t)) s.strike = true;
    if (t === 'SUP') s.va = 'sup'; if (t === 'SUB') s.va = 'sub';
    return s;
  };
  const walk = (n: Node, st: RunCss, href: string | undefined, li: { lvl: number; num: boolean; n: number } | undefined) => {
    if (n.nodeType === 3) {
      const t = (n as Text).data.replace(/[ \t\r\n]+/g, ' '); if (!t || (t === ' ' && !cur)) return;
      cur ??= { k: 'p', runs: [], li }; cur.runs.push({ t, css: st, href }); return;
    }
    if (n.nodeType !== 1) return;
    const e = n as HTMLElement, t = e.tagName;
    if (/^display:\s*none/i.test(e.getAttribute('style') ?? '') || /mso-list:\s*ignore/i.test(e.getAttribute('style') ?? '')) return;
    if (t === 'BR') { cur ??= { k: 'p', runs: [], li }; cur.runs.push({ t: '\n', css: st, href }); return; }
    if (t === 'TABLE') { flush(); const g = parseClipGrid(e as HTMLTableElement, css); if (g) out.push({ k: 'table', grid: g }); return; }
    if (e.dataset.poChart || e.dataset.chart) {
      const spec = specOf(e);
      if (spec) { const keep = cur as FlowItem | null; out.push({ k: 'chart', spec }); if (keep && !cur!.runs.length) cur = null; return; }
    }
    if (t === 'IMG') {
      const src = e.getAttribute('src') ?? ''; if (!/^(data:image\/|blob:)/i.test(src)) return;
      const ds = Object.fromEntries(declsOf(css, e)), px = (v: string | undefined, a: string) => (len(v) ?? 0) / 0.75 || +(e.getAttribute(a) ?? 0) || 0;
      const keep = cur as FlowItem | null; out.push({ k: 'img', src, w: px(ds.width, 'width'), h: px(ds.height, 'height') }); if (keep && !cur!.runs.length) cur = null; return;
    }
    const s = styled(e, st), u = t === 'A' ? e.getAttribute('href') ?? '' : '', h = /^(https?:|mailto:)/i.test(u) ? u : href;
    if (t === 'UL' || t === 'OL') {
      flush(); const lvl = li ? li.lvl + 1 : 0; let k = +(e.getAttribute('start') ?? 1) || 1;
      for (const c of Array.from(e.childNodes)) walk(c, s, h, { lvl, num: t === 'OL', n: c.nodeName === 'LI' ? k++ : k });
      flush(); return;
    }
    const block = e.matches(BLOCK);
    if (!block) { for (const c of Array.from(e.childNodes)) walk(c, s, h, li); return; }
    // đoạn trong mục danh sách (<li><p>…) là chính mục đó
    if (!(e.parentElement?.tagName === 'LI' && cur && !(cur as { runs: FlowRun[] }).runs.length)) flush();
    const ds = declsOf(css, e); let align: string | undefined; for (const [k, v] of ds) if (k === 'text-align') align = v;
    align ??= e.getAttribute('align') ?? undefined;
    const ml = /mso-list:\s*l\d+\s+level(\d+)/i.exec(e.getAttribute('style') ?? ''); // danh sách của Word là đoạn thường kèm mso-list
    const mine = ml ? { lvl: +ml[1] - 1, num: /^\s*(\d+|[a-z]{1,4})[.)]/i.test(e.textContent ?? ''), n: parseInt(e.textContent ?? '', 10) || 1 } : t === 'LI' || e.parentElement?.tagName === 'LI' ? li : undefined;
    const text = /^(P|H\d|LI|PRE)$/.test(t);
    if (text) cur ??= { k: 'p', runs: [], align, li: mine };
    for (const c of Array.from(e.childNodes)) {
      walk(c, s, h, mine ?? li);
      if (cur && align && !(cur as { align?: string }).align) (cur as { align?: string }).align = align;
    }
    flush();
  };
  for (const c of Array.from(doc.body.childNodes)) walk(c, {}, undefined, undefined);
  flush();
  // đoạn trống ở hai đầu và đoạn chỉ để ngăn bảng/ảnh
  const blank = (x: FlowItem | undefined) => !x || (x.k === 'p' && !x.runs.some((r) => r.t.trim()));
  return out.filter((x, i) => !(blank(x) && (i === 0 || i === out.length - 1 || out[i - 1].k !== 'p' || out[i + 1].k !== 'p')));
}
