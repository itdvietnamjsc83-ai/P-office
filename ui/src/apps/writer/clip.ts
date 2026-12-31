/* Sao chép – dán đoạn văn của Writer. Trình duyệt tự chép thì ghi cứng mọi kiểu tính được của từng chữ (giãn chữ căn đều, vị trí đẩy trang, khoảng
   trống chia trang…) vào nội dung; dán xong chữ mang theo khoảng trống cũ và không còn theo kiểu. Ở đây bộ nhớ tạm có hai bản:
   – bản riêng (MIME CLIP_MIME): đúng nội dung tài liệu, kèm kiểu và chú thích đang dùng → dán trong P.Office;
   – bản HTML thường: định dạng ghi thẳng vào từng đoạn, số đề mục thành chữ → dán sang Word, thư điện tử, trang web. */
import { TX_PARA, txOf } from './box-clip';
import { unspanBlocks } from './wshape';
import { fixSvg, gfxPng, packSvg, svgText } from './gfx';
import type { Look } from './paste-mode';
import { chartImg } from '../../shell/chart-clip';
import { cleanClone } from './history';
import { hasRels } from './objs-carry';
import { effective, type StyleDef } from './styles';
import { NUM_LIB, type NumFmt } from './textfmt';

export const CLIP_MIME = 'application/x-poffice-writer';
export interface WriterClip { v: 1; doc: string; html: string; mark: boolean; styles: StyleDef[]; notes: string[]; cells?: boolean; objs?: Record<string, string>; fmts?: NumFmt[]; looks?: Record<string, Look> }
/** Gói tệp của tài liệu vừa chép (cùng cửa sổ): để ảnh, đối tượng nhúng dán sang tài liệu khác giữ nguyên bản gốc */
let source: { doc: string; pack: (k: string) => Uint8Array | undefined } | null = null;
export interface DocObjs { keep?: Uint8Array; objs?: Record<string, string>; xsrc?: Record<string, Uint8Array>; numFmts?: NumFmt[] }

const BLOCK = /^(P|H[1-6]|LI|BLOCKQUOTE|PRE|DIV|UL|OL|TABLE|TBODY|THEAD|TFOOT|TR|TD|TH)$/;
const PARA = 'p, h1, h2, h3, h4, h5, h6, li, blockquote, pre';
const SKIP = '.pg-gap, .obj-layer, .ln-layer, .pg-ovl, .pg-und, .bnd-ovl, .toc-fr, .mk-hl';
const pt = (px: string) => Math.round((parseFloat(px) || 0) * 75) / 100;

/** kiểu tính được, ghi thẳng cho chương trình khác đọc */
function look(e: HTMLElement): string {
  const c = getComputedStyle(e), t = e.dataset?.b?.toUpperCase() ?? e.tagName, o: string[] = [], pc = e.parentElement ? getComputedStyle(e.parentElement) : c;
  const font = (all: boolean) => {
    if (all || c.fontFamily !== pc.fontFamily) o.push(`font-family:${c.fontFamily.replace(/"/g, "'")}`);
    if (all || c.fontSize !== pc.fontSize) o.push(`font-size:${pt(c.fontSize)}pt`);
    if (all || c.fontWeight !== pc.fontWeight) o.push(`font-weight:${+c.fontWeight >= 600 ? 'bold' : 'normal'}`);
    if (all || c.fontStyle !== pc.fontStyle) o.push(`font-style:${c.fontStyle}`);
    if (all || c.color !== pc.color) o.push(`color:${c.color}`);
    if (c.textTransform === 'uppercase') o.push('text-transform:uppercase');
    if (/underline|line-through/.test(c.textDecorationLine)) o.push(`text-decoration:${c.textDecorationLine}`);
    if (/^(super|sub)$/.test(c.verticalAlign)) o.push(`vertical-align:${c.verticalAlign}`);
  };
  const bg = () => { if (!/^(transparent|rgba\(.*, 0\))$/.test(c.backgroundColor) && c.backgroundColor !== pc.backgroundColor) o.push(`background-color:${c.backgroundColor}`); };
  if (/^(P|H[1-6]|LI|BLOCKQUOTE|PRE)$/.test(t)) {
    font(true); bg();
    const fs = parseFloat(c.fontSize) || 16, k = (parseFloat(c.lineHeight) || fs * 1.15) / (fs * (parseFloat(c.getPropertyValue('--lhf')) || 1.15));
    const mt = e.dataset.push !== undefined ? e.dataset.omt : pt(c.marginTop) + 'pt'; // lề trên đang cộng phần đẩy sang trang
    o.push(`text-align:${/^(center|right|justify)$/.test(c.textAlign) ? c.textAlign : 'left'}`, ...(mt ? [`margin-top:${mt}`] : []), `margin-bottom:${pt(c.marginBottom)}pt`,
      `margin-left:${pt(c.marginLeft)}pt`, `margin-right:${e.dataset.mirw !== undefined ? 0 : pt(c.marginRight)}pt`, `text-indent:${pt(c.textIndent)}pt`, `line-height:${Math.round(k * 100)}%`);
  } else if (t === 'TABLE') o.push(`border-collapse:${c.borderCollapse}`, `width:${pt(String(e.offsetWidth))}pt`);
  else if (t === 'TD' || t === 'TH') {
    o.push(`width:${pt(String(e.offsetWidth))}pt`, `vertical-align:${/^(top|middle|bottom)$/.test(c.verticalAlign) ? c.verticalAlign : 'top'}`, `padding:${pt(c.paddingTop)}pt ${pt(c.paddingRight)}pt ${pt(c.paddingBottom)}pt ${pt(c.paddingLeft)}pt`);
    for (const s of ['top', 'right', 'bottom', 'left']) { const w = parseFloat(c.getPropertyValue(`border-${s}-width`)), st = c.getPropertyValue(`border-${s}-style`); o.push(`border-${s}:${w > 0 && st !== 'none' ? `${Math.max(0.5, Math.round(w * 1.5) / 2)}pt ${st} ${e.style.getPropertyValue(`border-${s}-color`) || '#000'}` : 'none'}`); }
    bg();
  } else if (!BLOCK.test(t) && !/^(IMG|BR|SVG|COL|COLGROUP)$/i.test(t)) { font(false); bg(); }
  return o.join(';');
}

/** Phần tài liệu trong vùng bôi đen; null khi vùng nằm ngoài vùng soạn thảo hoặc rỗng */
export function selectionClip(r: Range, root: HTMLElement, all: StyleDef[], notes: string[], doc: string, objs: DocObjs): { inner: WriterClip; html: string; text: string } | null {
  if (r.collapsed || !root.contains(r.commonAncestorContainer)) return null;
  const el = (n: Node) => (n.nodeType === 1 ? (n as HTMLElement) : n.parentElement!);
  let ca = el(r.commonAncestorContainer);
  const tx = txOf(ca); // chữ trong hộp văn bản: chỉ chép chữ, không chép cả hộp (box-clip.ts)
  const inPara = ca.closest<HTMLElement>(tx ? TX_PARA : PARA), one = tx ? (inPara && tx.contains(inPara) && !inPara.querySelector('[data-b]') ? inPara : null) : inPara && root.contains(inPara) && !(inPara.tagName === 'LI' && r.intersectsNode(inPara.querySelector('ul, ol') ?? document.createComment(''))) ? inPara : null;
  if (!one && tx) {
    while (ca !== tx && !(/^(ul|ol|table)$/.test(ca.dataset.b ?? '') && !/^(li|ul|ol)$/.test(ca.parentElement!.dataset.b ?? ''))) ca = ca.parentElement!;
    if (ca !== tx) ca = ca.parentElement!;
  } else if (!one) {
    // mục danh sách, hàng/ô bảng: kèm vỏ danh sách/bảng để phần chép vẫn là danh sách, bảng
    while (ca !== root && !/^(TD|TH)$/.test(ca.tagName) && !(BLOCK.test(ca.parentElement!.tagName) && /^(UL|OL|TABLE)$/.test(ca.tagName))) ca = ca.parentElement!;
    if (ca !== root && /^(UL|OL|TABLE)$/.test(ca.tagName)) ca = ca.parentElement!;
  }
  const fn: string[] = [];
  const copy = (n: Node): Node | null => {
    if (!r.intersectsNode(n)) return null;
    if (n.nodeType === 3) { const t = n as Text, a = n === r.startContainer ? r.startOffset : 0, b = n === r.endContainer ? r.endOffset : t.length; return b > a ? document.createTextNode(t.data.slice(a, b)) : null; }
    if (n.nodeType !== 1) return null;
    const e = n as HTMLElement; if (e.matches(SKIP)) return null;
    const c = e.cloneNode(false) as HTMLElement;
    // đối tượng nguyên khối (hình vẽ, phương trình, trường…): chép trọn, bản HTML thường giữ kiểu của nó
    if (e.contentEditable === 'false' || e instanceof SVGElement) { if (e.contains(r.startContainer) && e.contains(r.endContainer)) return null; c.append(...Array.from(e.cloneNode(true).childNodes)); return c; }
    if (e.matches('sup.fnref')) { fn.push(notes[(parseInt(e.textContent ?? '', 10) || 0) - 1] ?? ''); c.textContent = e.textContent; return c; }
    if (e.tagName !== 'BR') c.setAttribute('data-xs', look(e));
    const num = e.dataset.sn ?? e.dataset.hn; if (num && r.startContainer !== e && !(e.contains(r.startContainer) && r.startOffset > 0)) c.setAttribute('data-xn', num);
    for (const k of Array.from(e.childNodes)) { const x = copy(k); if (x) c.appendChild(x); }
    // khối chỉ chạm ranh giới (vùng chọn kết thúc ở đầu đoạn sau) vẫn giữ lại: dấu đoạn cuối
    return c;
  };
  const box = document.createElement('div');
  if (one) {
    // trong một đoạn: chỉ chữ, kèm các thẻ định dạng bao quanh
    let chain: HTMLElement | null = el(r.commonAncestorContainer); let nodes: Node[] = [];
    if (r.commonAncestorContainer.nodeType === 3) { const x = copy(r.commonAncestorContainer); nodes = x ? [x] : []; } else nodes = Array.from(chain!.childNodes).map(copy).filter((x): x is Node => !!x);
    while (chain && chain !== one) { const c = chain.cloneNode(false) as HTMLElement; c.setAttribute('data-xs', look(chain)); c.append(...nodes); nodes = [c]; chain = chain.parentElement; }
    box.append(...nodes);
  } else for (const k of Array.from(ca.childNodes)) { const x = copy(k); if (x) box.appendChild(x); }
  if (!box.childNodes.length) return null;
  if (tx) box.innerHTML = unspanBlocks(box.innerHTML);
  // bôi đen từ đầu đoạn (kèm dấu đoạn): dấu trang đứng trước chữ đầu tiên thuộc phần được chọn
  const a0 = one || tx ? null : el(r.startContainer).closest<HTMLElement>(PARA);
  if (a0 && root.contains(a0)) {
    const pre = document.createRange(); pre.setStart(a0, 0); pre.setEnd(r.startContainer, r.startOffset);
    const first = box.querySelector<HTMLElement>(PARA);
    if (first && first.tagName === a0.tagName && !pre.toString().replace(/\u200b/g, '')) first.prepend(...Array.from(a0.querySelectorAll<HTMLElement>(':scope > a.bm')).filter((x) => pre.intersectsNode(x) && !r.intersectsNode(x)).map((x) => x.cloneNode(true)));
  }
  // vùng chọn dừng ở đầu đoạn kế tiếp: đã gồm dấu đoạn của đoạn trước
  let mark = false;
  if (!one) {
    const last = box.lastElementChild as HTMLElement | null, ez = el(r.endContainer).closest(tx ? TX_PARA : PARA);
    if (last?.matches(PARA) && box.childElementCount > 1 && ez && !last.textContent && !last.querySelector('img, svg, .kobj, .eq') && (ez.textContent || r.endContainer === ez && r.endOffset === 0)) { last.remove(); mark = true; }
    else if (last && !last.matches(PARA)) mark = true;
  }
  const body = cleanClone(box) as HTMLElement;
  const strip = (h: HTMLElement, re: RegExp) => { for (const x of [h, ...Array.from(h.querySelectorAll('*'))]) for (const a of Array.from(x.attributes)) if (re.test(a.name)) x.removeAttribute(a.name); };
  const inner = body.cloneNode(true) as HTMLElement; strip(inner, /^data-(xs|xn|zz|hn)$/);
  inner.querySelectorAll('mark.cmt').forEach((m) => m.replaceWith(...Array.from(m.childNodes)));
  body.querySelectorAll('.hpm, a.bm').forEach((x) => x.remove());
  body.querySelectorAll('.chart[data-chart]').forEach((x) => { const im = chartImg(x); if (im) x.replaceWith(im); });
  const lines: string[] = [];
  body.querySelectorAll<HTMLElement>('[data-xn]').forEach((x) => x.insertBefore(document.createTextNode(x.getAttribute('data-xn') + '\u00a0'), x.firstChild));
  body.querySelectorAll('[data-xs]').forEach((x) => { const s = x.getAttribute('data-xs')!; if (s) x.setAttribute('style', s); else x.removeAttribute('style'); });
  body.querySelectorAll('p, li, h1, h2, h3, h4, h5, h6').forEach((p) => { if (!p.textContent && !p.childNodes.length) p.innerHTML = '&nbsp;'; });
  strip(body, /^(data-(?!po-chart$).*|class|contenteditable)$/);
  const txt = (e: Element) => Array.from(e.childNodes).map(function f(n): string { return n.nodeType === 3 ? (n as Text).data : (n as Element).tagName === 'BR' ? '\n' : Array.from(n.childNodes).map(f).join(''); }).join('');
  const read = (e: Element) => { for (const k of Array.from(e.children)) { if (k.matches('tr')) lines.push(Array.from(k.children).map((c) => txt(c).replace(/\s*\n\s*/g, ' ').trim()).join('\t')); else if (k.matches(PARA) && !k.querySelector('ul, ol, table')) lines.push(txt(k)); else read(k); } };
  if (one) lines.push(txt(body)); else read(body);
  return {
    inner: packClip(inner.innerHTML, all, fn, doc, objs, { mark }),
    html: `<html><body><!--StartFragment-->${body.innerHTML}<!--EndFragment--></body></html>`,
    text: lines.join('\n').replace(/\u200b/g, '') + (mark ? '\n' : ''),
  };
}

/** Bản riêng của một phần chép: kèm kiểu tự tạo đang dùng (và các kiểu nó dựa vào), XML gốc của đối tượng */
export function packClip(html: string, all: StyleDef[], notes: string[], doc: string, d: DocObjs, x: { mark?: boolean; cells?: boolean }): WriterClip {
  const t = document.createElement('template'); t.innerHTML = html;
  const need = new Map<string, StyleDef>(), objs: Record<string, string> = {};
  const add = (id?: string) => { const s = id && !need.has(id) ? all.find((y) => y.id === id) : undefined; if (s) { need.set(s.id, s); add(s.base); add(s.next); } };
  t.content.querySelectorAll<HTMLElement>('[data-ps], [data-cs]').forEach((e) => { add(e.dataset.ps); add(e.dataset.cs); });
  t.content.querySelectorAll('[data-kobj]').forEach((e) => { const k = e.getAttribute('data-kobj')!; if (d.objs?.[k]) objs[k] = d.objs[k]; });
  const nf = new Set(Array.from(t.content.querySelectorAll('[data-nf]'), (e) => e.getAttribute('data-nf')));
  source = { doc, pack: (k) => d.xsrc?.[k] ?? d.keep };
  return { v: 1, doc, html, mark: !!x.mark, ...(x.cells ? { cells: true } : {}), styles: [...need.values()], notes, objs, fmts: (d.numFmts ?? []).filter((f) => nf.has(f.id)) };
}

export interface ClipIn { html: string; mark: boolean; cells: boolean; notes: string[]; styles: StyleDef[]; objs: Record<string, string>; xsrc: Record<string, Uint8Array>; fmts: NumFmt[]; same: boolean; looks: Record<string, Look> }
/** Đọc bản riêng để dán vào tài liệu doc. Dán sang tài liệu khác: gỡ những gì trỏ về tài liệu nguồn, trả về kiểu và đối tượng phải mang theo */
export function readClip(raw: string, doc: string, ed: HTMLElement, all: StyleDef[], file: Record<string, string> = {}): ClipIn | null {
  let c: WriterClip; try { c = JSON.parse(raw) as WriterClip; } catch { return null; }
  if (c?.v !== 1 || typeof c.html !== 'string') return null;
  const same = c.doc === doc, t = document.createElement('template'); t.innerHTML = c.html;
  const notes = Array.isArray(c.notes) ? c.notes : [], got: ClipIn = { html: '', mark: !!c.mark, cells: !!c.cells, notes, styles: [], objs: {}, xsrc: {}, fmts: [], same, looks: {} };
  t.content.querySelectorAll('script, style, iframe, object, embed, link, meta, base, form').forEach((e) => e.remove());
  // kiểu: tài liệu đích đã có kiểu cùng mã hoặc cùng tên thì theo kiểu của tài liệu đích, như Word
  const ren = new Map<string, string>(), names = new Map([...Object.entries(file).map(([id, n]) => [n.toLowerCase(), id] as const), ...all.map((y) => [y.name.toLowerCase(), y.id] as const)]);
  const has = (id: string) => id in file || all.some((y) => y.id === id);
  if (!same && Array.isArray(c.styles)) {
    for (const s of c.styles) { const o = has(s.id) ? undefined : names.get(s.name.toLowerCase()); if (o) ren.set(s.id, o); }
    const to = (id?: string) => (id ? ren.get(id) ?? id : id);
    for (const s of c.styles) {
      if (ren.has(s.id) || has(s.id)) continue;
      const n = s.para.num;
      got.styles.push({ ...s, up: undefined, own: undefined, base: to(s.base), next: to(s.next), key: undefined, mod: true, para: { ...s.para, ...(n ? { num: { ...n, nid: undefined, sig: undefined, ...(n.list ? { list: `${c.doc}~${n.list}` } : {}) } } : {}) } });
    }
  }
  if (!same && Array.isArray(c.fmts)) got.fmts = c.fmts.filter((f) => !NUM_LIB.some((l) => l.id === f.id)).map((f) => ({ ...f, id: `${c.doc}-${f.id}` }));
  t.content.querySelectorAll<HTMLElement>('*').forEach((e) => {
    for (const a of Array.from(e.attributes)) if (/^on/i.test(a.name) || a.name === 'srcdoc' || (/^(href|src|xlink:href|action|formaction)$/i.test(a.name) && /^\s*(javascript|vbscript|data:text)/i.test(a.value.replace(/[\u0000-\u0020]/g, '')))) e.removeAttribute(a.name);
    if (!same) {
      delete e.dataset.ox;
      // danh sách của tệp nguồn: mã lạ với tài liệu đích → khi lưu tạo danh sách mới
      if (e.dataset.num) e.dataset.num = `${c.doc}-${e.dataset.num}`;
      if (e.dataset.nf && got.fmts.some((f) => f.id === `${c.doc}-${e.dataset.nf}`)) e.dataset.nf = `${c.doc}-${e.dataset.nf}`;
      for (const k of ['ps', 'cs']) if (e.dataset[k] && ren.has(e.dataset[k]!)) e.dataset[k] = ren.get(e.dataset[k]!)!;
      // mục danh sách: vị trí số và chữ trong tệp nguồn nằm ở danh sách của tệp → ghi vào chính mục đó
      if (e.tagName === 'LI' && !e.dataset.lt && (e.style.marginLeft || e.style.textIndent)) { const tw = (v: string) => Math.round((parseFloat(v) || 0) * (/px$/.test(v) ? 15 : 20)); e.dataset.lt = String(tw(e.style.marginLeft)); e.dataset.lh = String(-tw(e.style.textIndent)); }
      // kiểu của tài liệu đích bật Giữ với đoạn sau thì đoạn dán cũng theo (lưu, mở lại không đổi chỗ ngắt trang)
      if (e.dataset.ps && !e.dataset.keep && effective(e.dataset.ps, all)?.para.keepNext) e.dataset.keep = '1';
      // số của danh sách riêng mà đoạn trỏ tới (chỉ có trong tệp nguồn) → thành chữ
      if (e.dataset.pnum) { const n = e.dataset.sn; for (const k of ['pnum', 'pilvl', 'snx', 'sn', 'nj']) delete e.dataset[k]; if (n) e.insertBefore(document.createTextNode(n + ' '), e.firstChild); }
      const k = e.dataset.kobj;
      if (k) {
        const xml = c.objs?.[k], k2 = k.includes('~') ? k : `${c.doc}~${k}`, pk = source?.doc === c.doc ? source.pack(k) : undefined;
        if (xml && (!hasRels(xml) || pk)) { e.dataset.kobj = k2; got.objs[k2] = xml; if (hasRels(xml)) got.xsrc[k2] = pk!; }
        else delete e.dataset.kobj; // không còn gói nguồn: ảnh, biểu đồ ghi lại từ dữ liệu đang có
      }
    }
    if (e.id && ed.querySelector(`[id="${e.id.replace(/["\\]/g, '\\$&')}"]`)) { if (e.matches('a.bm')) e.remove(); else e.removeAttribute('id'); } // dấu trang ở lại với bản gốc
    if (e.matches('sup.fnref')) e.setAttribute('data-new', '1');
  });
  for (const [k, v] of Object.entries(c.looks ?? {})) got.looks[ren.get(k) ?? k] = v;
  got.html = t.innerHTML;
  return got;
}
/** Ảnh vector (SVG dựng từ EMF) không còn bản gốc: Word không đọc SVG trần → đổi thành PNG nét gấp ba */
export function rasterSvg(root: HTMLElement, done: () => void) {
  root.querySelectorAll<HTMLImageElement>('img[src^="data:image/svg"]:not([data-kobj])').forEach((im) => {
    const w = im.offsetWidth, h = im.offsetHeight; if (!w || !h) return;
    void svgText(im.src).then((x) => fixSvg(x, 0, 0)).then(async (f) => { if (!f) return; const png = await gfxPng(f.svg, w, h), a = packSvg(f.svg); im.src = png; if (a.length < 400_000) im.dataset.svg = a; done(); }).catch(() => { /* ảnh hỏng: để nguyên */ });
  });
}
