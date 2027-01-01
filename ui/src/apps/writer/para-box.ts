/* Khung viền đoạn như Word (W146, 28/12/2026): các đoạn liền nhau có viền và thụt lề giống hệt nhau nằm chung MỘT khung – chỉ đoạn đầu có viền trên, đoạn cuối có viền
   dưới, hai cạnh bên chạy liền qua khoảng cách giữa các đoạn; đường kẻ giữa các đoạn chỉ có khi đặt viền trong (w:between, data-bxb). Bìa hồ sơ đóng khung bằng viền
   đoạn trước đây hiện mỗi dòng một khung, đẩy bìa dài sang trang hai. Nét ghép (đậm ngoài mảnh trong…, data-bxk = "kiểu|w:sz") vẽ bằng border-image nên chữ không đổi chỗ.
   Dấu data-bxi chỉ để hiển thị (luật CSS sinh theo từng loại khung), không vào Hoàn tác, không ghi vào tệp. */
import { strokesFor, type LineStyle } from './borders';

type Kind = { line: LineStyle; sz: number };
/** kiểu nét ghép của Word có vẽ riêng (còn lại CSS vẽ được) */
export const boxKind = (e: HTMLElement): Kind | null => { const m = /^(\w+)\|([\d.]+)$/.exec(e.dataset.bxk ?? ''); return m ? { line: m[1] as LineStyle, sz: +m[2] } : null; };
/** bề dày cả nét ghép (pt) – bề dày viền của thẻ đoạn */
export const kindWidth = (line: LineStyle, sz: number) => +((strokesFor(line, sz / 8).total * 72) / 96).toFixed(3);

type Side = 'top' | 'right' | 'bottom' | 'left';
const SIDES: Side[] = ['top', 'right', 'bottom', 'left'];
type Edge = { w: number; style: string; color: string };
const f2 = (n: number) => +n.toFixed(2);
/** nét đôi mảnh dưới 3 điểm ảnh: trình duyệt tô đặc thành một nét → vẽ đủ hai nét và khe, bề dày viền (chỗ chiếm trên trang) giữ nguyên */
const thin = (x: Edge) => x.style === 'double' && x.w > 0 && x.w < 3;
/** ảnh khung: phần giữa 24 px, các cạnh dày đúng bề dày viền; cạnh nào bỏ thì hai cạnh bên chạy thẳng tới mép */
function frame(e0: Record<Side, Edge>, kind: Kind | null, out = 0): string {
  // vẽ lấn VÀO trong khung (không nở ra ngoài: Safari cắt mất nét ngoài ở cạnh phải, cạnh dưới)
  const e = kind ? e0 : (Object.fromEntries(SIDES.map((k) => [k, thin(e0[k]) ? { ...e0[k], w: 3 } : e0[k]])) as Record<Side, Edge>);
  const M = 24, l = e.left.w, r = e.right.w, t = e.top.w, b = e.bottom.w, W = l + r + M, H = t + b + M; let s = '';
  const bands = (x: Edge): [number, number][] => {
    if (!x.w) return [];
    if (kind) { const k = strokesFor(kind.line, kind.sz / 8), q = x.w / k.total; return k.list.map((a) => [(a.d - a.w / 2) * q, a.w * q]); }
    return x.style === 'double' ? [[0, x.w / 3], [(x.w * 2) / 3, x.w / 3]] : [[0, x.w]];
  };
  const dash = (x: Edge) => (x.style === 'dashed' ? 14 : x.style === 'dotted' ? 12 : 0);
  const bar = (x: number, y: number, w: number, h: number, c: string) => { if (w > 0 && h > 0) s += `<rect x="${f2(x)}" y="${f2(y)}" width="${f2(w)}" height="${f2(h)}" fill="${c}"/>`; };
  const n = Math.max(...SIDES.map((k) => bands(e[k]).length));
  for (let i = 0; i < n; i++) {
    const B = (k: Side) => bands(e[k])[i], in0 = (k: Side) => B(k)?.[0] ?? 0;
    // cạnh ngang chạy trọn từ nét cùng thứ tự bên trái sang bên phải, cạnh dọc chạy từ trên xuống: góc vuông kín
    if (B('top')) { const [d, w] = B('top')!; bar(in0('left'), d, l, w, e.top.color); bar(l, d, dash(e.top) || M, w, e.top.color); bar(l + M, d, r - in0('right'), w, e.top.color); }
    if (B('bottom')) { const [d, w] = B('bottom')!; bar(in0('left'), H - d - w, l, w, e.bottom.color); bar(l, H - d - w, dash(e.bottom) || M, w, e.bottom.color); bar(l + M, H - d - w, r - in0('right'), w, e.bottom.color); }
    if (B('left')) { const [d, w] = B('left')!; bar(d, in0('top'), w, t - in0('top'), e.left.color); bar(d, t, w, dash(e.left) || M, e.left.color); bar(d, t + M, w, b - in0('bottom'), e.left.color); }
    if (B('right')) { const [d, w] = B('right')!; bar(W - d - w, in0('top'), w, t - in0('top'), e.right.color); bar(W - d - w, t, w, dash(e.right) || M, e.right.color); bar(W - d - w, t + M, w, b - in0('bottom'), e.right.color); }
  }
  // ảnh phóng 16 lần (viewBox giữ nguyên): Safari ở vùng soạn zoom 16 cắt lát ảnh nhỏ lệch, mất nét ngoài ở cạnh phải và cạnh dưới của khung nhiều nét
  const U = 16, svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${f2(W * U)}" height="${f2(H * U)}" viewBox="0 0 ${f2(W)} ${f2(H)}" shape-rendering="crispEdges">${s}</svg>`;
  const rep = SIDES.some((k) => dash(e[k])) ? 'round' : 'stretch';
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}") ${[t, r, b, l].map((v) => f2(v * U)).join(' ')} / ${[t, r, b, l].map((v) => f2(v) + 'px').join(' ')} / 0 0 ${f2(out)}px 0 ${rep}`;
}

let sheet: HTMLStyleElement | null = null;
const known = new Map<string, string>();
const ruleOf = (css: string): string => {
  const o = known.get(css); if (o) return o;
  const id = 'b' + (known.size + 1); known.set(css, id);
  if (!sheet || !sheet.isConnected) { sheet = document.createElement('style'); sheet.dataset.po = 'para-box'; document.head.appendChild(sheet); }
  // lặp [data-bxi] để thắng luật nét mảnh 1 px theo tỉ lệ phóng (.doc p[style*="border-…:1pt"])
  sheet.appendChild(document.createTextNode(`.ed [data-bxi="${id}"][data-bxi]{${css}}\n`));
  return id;
};

const TAG = 'p,h1,h2,h3,h4,h5,h6,blockquote', skip = (e: Element) => e.classList.contains('pg-gap');
export function markBoxes(root: HTMLElement) {
  const all = (q: string) => Array.from(root.querySelectorAll<HTMLElement>(q));
  const had = all( '[data-bxi]'), cand = new Set<HTMLElement>();
  all(TAG.split(',').map((t) => `${t}[style*="border"]`).join(',')).forEach((e) => cand.add(e));
  // đoạn có viền theo kiểu (Title…): dò một đoạn của mỗi kiểu
  const byStyle = new Map<string, boolean>(), lined = (e: HTMLElement) => { const cs = getComputedStyle(e); return SIDES.some((k) => cs.getPropertyValue(`border-${k}-style`) !== 'none'); };
  all('p[data-ps],h1,h2,h3').forEach((e) => { const k = e.tagName + (e.dataset.ps ?? ''); let v = byStyle.get(k); if (v === undefined) { const o = e.dataset.bxi; if (o) delete e.dataset.bxi; v = lined(e); if (o) e.dataset.bxi = o; byStyle.set(k, v); } if (v) cand.add(e); });
  if (!cand.size) { had.forEach((e) => e.removeAttribute('data-bxi')); return; }
  had.forEach((e) => { delete e.dataset.bxi; });
  type Info = { e: HTMLElement; sig: string; ed: Record<Side, Edge>; mt: number; mb: number; kind: Kind | null; btw: string };
  const memo = new Map<HTMLElement, Info | null>();
  const info = (e: HTMLElement): Info | null => {
    const m = memo.get(e); if (m !== undefined) return m;
    if (!cand.has(e)) { memo.set(e, null); return null; }
    const cs = getComputedStyle(e), ed = Object.fromEntries(SIDES.map((k) => { const style = cs.getPropertyValue(`border-${k}-style`), on = style !== 'none' && style !== 'hidden'; return [k, { w: on ? parseFloat(cs.getPropertyValue(`border-${k}-width`)) || 0 : 0, style, color: cs.getPropertyValue(`border-${k}-color`) }]; })) as Record<Side, Edge>;
    const btw = e.dataset.bxb ?? '', any = SIDES.some((k) => ed[k].w);
    const v = !any && !btw ? null : { e, ed, kind: boxKind(e), btw, mt: e.dataset.push ? parseFloat(e.dataset.omt ?? '') || 0 : parseFloat(cs.marginTop) || 0, mb: parseFloat(cs.marginBottom) || 0, sig: SIDES.map((k) => `${ed[k].w} ${ed[k].w ? ed[k].style + ed[k].color : ''}`).join('|') + `|${cs.marginLeft}|${cs.marginRight}|${cs.paddingLeft}|${cs.paddingRight}|${e.dataset.bxk ?? ''}|${btw}` };
    memo.set(e, v); return v;
  };
  const near = (e: HTMLElement, d: 'previousElementSibling' | 'nextElementSibling') => { let n = e[d]; while (n && (skip(n) || (n as HTMLElement).classList.contains('hid'))) n = n[d]; return n as HTMLElement | null; };
  const want = new Map<HTMLElement, string>();
  for (const e of cand) {
    const me = info(e); if (!me) continue;
    const p = near(e, 'previousElementSibling'), n = near(e, 'nextElementSibling'), pi = p && info(p), ni = n && info(n), up = !!pi && pi.sig === me.sig, dn = !!ni && ni.sig === me.sig;
    if (!up && !dn && !me.kind && !SIDES.some((k) => thin(me.ed[k]))) continue;
    if (!SIDES.some((k) => me.ed[k].w) && !(up && me.btw)) continue;
    const ed = { ...me.ed }, NO: Edge = { w: 0, style: 'none', color: '#000' }; let css = '';
    if (up) {
      const b = me.btw ? /^([\d.]+)pt (\w+) (\S+?)(?:,([\d.]+))?$/.exec(me.btw) : null;
      if (b) { ed.top = { w: Math.max(1, (+b[1] * 96) / 72), style: b[2], color: b[3] }; css += `border-top:${f2(ed.top.w)}px solid ${b[3]}!important;padding-top:${b[4] ?? 1}pt!important;`; } else { ed.top = NO; css += 'border-top-width:0!important;padding-top:0!important;'; }
    }
    let gap = 0; if (dn) { ed.bottom = NO; css += 'border-bottom-width:0!important;padding-bottom:0!important;'; gap = Math.max(0, me.mb, ni!.mt); if (e.dataset.cspz?.includes('b') && n!.dataset.cspz?.includes('t')) gap = 0; gap += 1; } // chồng 1 px lên đoạn sau: vị trí lẻ điểm ảnh không hở nét
    // khung một nét liền, chỉ có cạnh trên/dưới, không có cạnh bên: viền thường của trình duyệt là đủ
    if (me.kind || ((ed.left.w || ed.right.w) && (dn || up)) || SIDES.some((k) => thin(ed[k]))) css += `border-image:${frame(ed, up && me.btw ? null : me.kind, gap)};`;
    want.set(e, ruleOf(css));
  }
  want.forEach((v, e) => { e.dataset.bxi = v; });
}
