/* Theo dõi đổi định dạng và thêm/xóa hàng bảng như Word.
   - Đổi định dạng chữ: chữ bọc trong <span class="fc" data-fo="khung định dạng cũ"> ↔ w:rPr/w:rPrChange.
   - Đổi định dạng đoạn: khối mang data-pf = JSON định dạng cũ ↔ w:pPr/w:pPrChange.
   - Hàng thêm/xóa: tr[data-rv="ins|del"] ↔ w:trPr/w:ins|w:del.
   Không gắn vào từng lệnh: mỗi lần chốt một bước Hoàn tác (history.ts) so bản trước với bản sau, khối nào giữ nguyên chữ mà định dạng khác
   thì đánh dấu – nên mọi lệnh, hộp thoại, chổi định dạng, kiểu đều được theo dõi. */
import { fmtFromEl, type RunFmt } from './docx-write';
import { deleteRows } from './TableTools';

export type Who = { author: string; time: string; cls: string };
const BLK = 'p, h1, h2, h3, h4, h5, h6, li, blockquote, pre';
const LEAF = BLK + ', td, th';
const NESTED = /^(UL|OL|TABLE|P|DIV|H[1-6]|BLOCKQUOTE|PRE)$/;
const ATOM = 'img, svg, canvas, sup.fnref, .eq, .fld, .mf, .cite, .kobj, .chart, .shape, .wsh, .tabst, [contenteditable="false"]';
/** khung không phải định dạng: giữ nguyên khi trả lại định dạng cũ */
const KEEP = 'ins.tc, del.tc, .fc, mark.cmt, a, .jbk, .nbs';

/* ---------- định dạng chữ ---------- */
const keyOf = (f: RunFmt) => JSON.stringify([f.b, f.i, f.u, f.uv, f.s, f.sub, f.sup, f.font?.toLowerCase(), f.size, f.color, f.bg, f.hl, f.caps, f.sc, f.rStyle, f.hidden, f.ls].map((v) => v || (v === 0 ? 0 : 0)));
const chainOf = (n: Node, b: Element): HTMLElement[] => { const o: HTMLElement[] = []; for (let e = n.parentElement; e && e !== b; e = e.parentElement) if (!e.matches(KEEP)) o.unshift(e); return o; };
const shell = (ch: HTMLElement[]): string => { let h: HTMLElement | null = null; for (const e of [...ch].reverse()) { const c = e.cloneNode(false) as HTMLElement; if (h) c.appendChild(h); h = c; } return h?.outerHTML ?? ''; };
const unshell = (html: string): HTMLElement[] => { const t = document.createElement('template'); t.innerHTML = html; const o: HTMLElement[] = []; for (let e = t.content.firstElementChild; e; e = e.firstElementChild) o.push(e as HTMLElement); return o; };
export const foldFmt = (ch: Element[], f: RunFmt = {}) => ch.reduce((a, e) => fmtFromEl(e, a), f);

/** nút chữ của chính khối (không gồm khối, danh sách, bảng lồng bên trong, đối tượng) */
function texts(b: Element): Text[] {
  const o: Text[] = [];
  const walk = (n: Node) => { for (const k of Array.from(n.childNodes)) {
    if (k.nodeType === 3) { if ((k as Text).data) o.push(k as Text); continue; }
    if (k.nodeType !== 1 || NESTED.test((k as Element).tagName) || (k as Element).matches('.pg-gap, a.bm, .hpm')) continue;
    if (!(k as Element).matches(ATOM)) walk(k);
  } };
  walk(b); return o;
}
const leaves = (els: Element[]) => els.flatMap((e) => [...(e.matches(LEAF) ? [e] : []), ...Array.from(e.querySelectorAll(LEAF))]).filter((e) => !e.closest('.pg-gap, .toc, .biblio')) as HTMLElement[];
const own = (e: Element | null | undefined, w: Who) => !!e && ((e as HTMLElement).dataset.author ?? '') === w.author;

/* ---------- định dạng đoạn ---------- */
const PATTR = ['data-ps', 'data-keep', 'data-pbb', 'data-wc', 'data-tabs', 'data-csp', 'data-outline', 'data-olp', 'data-nonum', 'data-nlvl', 'data-nrg', 'data-nstart', 'data-pnum', 'data-pilvl', 'data-lt', 'data-lh', 'data-asp', 'data-bxl', 'data-bxr', 'data-bxk', 'data-bxb', 'align'];
const PCSS = /^(text-align|text-indent|margin|padding|line-height|border|background|break|page-break|--hang$|--hgap$)/;
export type OldPara = { /** thẻ */ t: string; /** class */ c?: string; /** style */ s?: string; a?: Record<string, string>; /** khung danh sách bao quanh (ngoài → trong) */ l?: string[]; /** w:pPr gốc trong tệp */ x?: string };
const lists = (b: Element) => { const o: Element[] = []; if (b.tagName === 'LI') for (let e = b.parentElement; e && !/^(TD|TH)$/.test(e.tagName); e = e.parentElement) if (/^(UL|OL)$/.test(e.tagName)) o.unshift(e); return o; };
export function paraOf(b: HTMLElement): OldPara {
  const a: Record<string, string> = {}; for (const k of PATTR) { const v = b.getAttribute(k); if (v !== null) a[k] = v; }
  const l = lists(b).map((e) => (e.cloneNode(false) as Element).outerHTML);
  return { t: b.tagName.toLowerCase(), c: b.className || undefined, s: b.getAttribute('style') || undefined, a: Object.keys(a).length ? a : undefined, l: l.length ? l : undefined };
}
const mk = (o: OldPara) => { const e = document.createElement(o.t); if (o.c) e.className = o.c; if (o.s) e.setAttribute('style', o.s); for (const [k, v] of Object.entries(o.a ?? {})) e.setAttribute(k, v); return e; };
const listSig = (h: string) => { const e = unshell(h)[0]; return [e.tagName, e.className, ...['data-nf', 'data-bu', 'data-bu1', 'data-bu2', 'data-bu3', 'data-bup', 'data-buc', 'type'].map((k) => e.getAttribute(k)), e.style.listStyleType]; };
/** phần định dạng đoạn dùng để so (bỏ cỡ/phông chữ và số đo phông mà bộ dựng tự đặt ở thẻ đoạn) */
function paraKey(o: OldPara): string {
  const e = mk(o), css: string[] = [];
  for (const k of Array.from(e.style)) { if (!PCSS.test(k)) continue; const v = e.style.getPropertyValue(k); if (!(k === 'line-height' && /--lhf/.test(v) && /var\(--lh,/.test(v))) css.push(k + ':' + v); }
  return JSON.stringify([o.t, (o.c ?? '').split(/\s+/).filter((x) => x && x !== 'hid').sort(), css.sort(), PATTR.map((k) => o.a?.[k] ?? ''), (o.l ?? []).map(listSig)]);
}
/** Khóa so định dạng chữ của một nút trong khối (dùng khi so sánh hai tài liệu); base: tính cả cỡ/phông ở thẻ đoạn */
export const runKey = (n: Node, b: Element, base: boolean) => keyOf(foldFmt(chainOf(n, b), base ? foldFmt([b]) : {}));
/** Kết quả so sánh: đưa đoạn chữ [s, e) của nút t về định dạng của nút src (trong khối sb), ghi dấu đổi định dạng. Trả về false khi chữ
 *  nằm trong liên kết, nhận xét… (không đổi khung ngoài được) */
export function retype(t: Text, s: number, e: number, b: Element, src: Node, sb: Element, w: Who): boolean {
  const D = t.ownerDocument!; for (let p = t.parentElement; p && p !== b; p = p.parentElement) if (p.matches(KEEP) || p.matches(ATOM)) return false;
  const ch = chainOf(t, b), fc = D.createElement('span');
  fc.className = 'fc ' + w.cls; fc.dataset.author = w.author; fc.dataset.time = w.time; fc.dataset.fo = shell(ch);
  const r = D.createRange(); r.setStart(t, s); r.setEnd(t, e); r.surroundContents(fc);
  // đưa dấu ra ngoài mọi khung định dạng cũ; phần chữ phía sau vào bản sao của khung
  for (let p = fc.parentElement!; p !== b; p = fc.parentElement!) {
    const rest: ChildNode[] = []; for (let x = fc.nextSibling; x; x = x.nextSibling) rest.push(x);
    if (rest.length) { const c = p.cloneNode(false) as Element; c.removeAttribute('id'); c.append(...rest); p.after(c); }
    p.after(fc); if (!p.firstChild) p.remove();
  }
  let h: HTMLElement = fc; for (const x of chainOf(src, sb).reverse()) { const c = x.cloneNode(false) as HTMLElement; c.removeAttribute('id'); h.before(c); c.appendChild(h); h = c; }
  return true;
}
/** Kết quả so sánh: khối b (bản gốc) nhận định dạng đoạn của khối r (bản sửa), ghi dấu đổi định dạng. Không áp dụng cho mục danh sách, ô bảng */
export function repara(b: HTMLElement, r: HTMLElement, w: Who): HTMLElement | null {
  const a = paraOf(b), n = paraOf(r); if (a.l || n.l || /^(td|th|li)$/.test(a.t) || /^(td|th|li)$/.test(n.t) || paraKey(a) === paraKey(n)) return null;
  const e = b.ownerDocument.importNode(mk(n), false); e.append(...Array.from(b.childNodes)); b.replaceWith(e);
  e.dataset.pf = JSON.stringify(a); e.dataset.pfa = w.author; e.dataset.pft = w.time; return e;
}
export const oldPara = (b: HTMLElement): OldPara | null => { try { return JSON.parse(b.dataset.pf ?? '') as OldPara; } catch { return null; } };
const clearPf = (b: HTMLElement) => { delete b.dataset.pf; delete b.dataset.pfa; delete b.dataset.pft; };

/** Đưa khối ra khỏi danh sách: danh sách tách thành phần trên và phần dưới */
function outOfList(b: HTMLElement): void {
  while (b.parentElement && /^(UL|OL|LI)$/.test(b.parentElement.tagName)) {
    const p = b.parentElement, rest: Node[] = []; for (let n = b.nextSibling; n; n = n.nextSibling) rest.push(n);
    p.after(b);
    if (rest.some((n) => n.nodeType === 1 || (n.textContent ?? '').trim())) {
      const q = p.cloneNode(false) as HTMLElement; q.removeAttribute('id'); q.removeAttribute('data-ox'); q.append(...rest); b.after(q);
      if (q.tagName === 'OL') { // số chạy tiếp như Word
        const v = +(p.style.getPropertyValue('--start') || (parseInt(p.getAttribute('start') ?? '1', 10) || 1) - 1) + p.querySelectorAll(':scope > li').length;
        q.setAttribute('start', String(v + 1)); q.style.setProperty('--start', String(v)); delete q.dataset.cont;
      }
    }
    if (!p.querySelector('li') && !(p.tagName === 'LI' && (p.textContent ?? '').trim())) p.remove();
  }
}
/** Danh sách con của mục li ở lại trong danh sách, ngay sau mục */
function dropSub(b: HTMLElement) { const sub = Array.from(b.children).filter((k) => /^(UL|OL)$/.test(k.tagName)); if (sub.length) b.after(...sub); }
/** Bỏ danh sách của các mục (nút Dấu đầu dòng/Đánh số bấm lại, Bỏ danh sách): mục thành đoạn văn, giữ định dạng khác và XML gốc.
    Lệnh có sẵn của trình duyệt để chữ trần ngoài đoạn và ghi cứng kiểu tính được vào chữ */
export function unlist(items: HTMLElement[]) {
  const s = window.getSelection(), sp = s?.rangeCount ? [s.anchorNode!, s.anchorOffset, s.focusNode!, s.focusOffset] as const : null;
  const to = new Map<Node, HTMLElement>();
  for (const b of items) {
    if (b.tagName !== 'LI') continue;
    dropSub(b); outOfList(b);
    const p = document.createElement('p'); for (const a of Array.from(b.attributes)) if (!/^(value|data-(lt|lh|wi|suff|sn|num|ilvl))$/.test(a.name)) p.setAttribute(a.name, a.value);
    for (const k of ['margin-left', 'text-indent', '--wt', '--hang', '--hgap']) p.style.removeProperty(k); if (!p.getAttribute('style')) p.removeAttribute('style');
    if (p.dataset.ps) p.dataset.nonum = '1';
    p.append(...Array.from(b.childNodes)); if (!p.firstChild) p.appendChild(document.createElement('br')); b.replaceWith(p); to.set(b, p);
  }
  if (sp && s) { const a = to.get(sp[0]) ?? sp[0], z = to.get(sp[2]) ?? sp[2]; if (a.isConnected && z.isConnected) s.setBaseAndExtent(a, sp[1], z, sp[3]); }
}
/** Giảm một cấp các mục danh sách: mục ra ngoài danh sách con, đứng ngay sau mục cha; các mục phía dưới cùng danh sách con ở nguyên cấp
    (thành danh sách con của mục vừa ra). Lệnh của trình duyệt chỉ hiểu danh sách con đặt trực tiếp trong danh sách, còn danh sách con
    nằm trong mục cha (tệp mở vào, dán từ web) thì nó dồn chữ vào mục cha. Trả về false khi có mục ở cấp ngoài cùng hoặc không phải mục. */
export function outdentLis(items: HTMLElement[]): boolean {
  if (!items.length || items.some((b) => b.tagName !== 'LI' || !b.parentElement?.parentElement?.closest('ul, ol'))) return false;
  const s = window.getSelection(), sp = s?.rangeCount ? [s.anchorNode!, s.anchorOffset, s.focusNode!, s.focusOffset] as const : null;
  const all = new Set<Element>(items), inner = (b: Element) => { for (let e = b.parentElement; e; e = e.parentElement) if (all.has(e)) return true; return false; };
  for (const li of items.filter((b) => !inner(b))) {
    const l = li.parentElement as HTMLElement, host = l.parentElement as HTMLElement;
    if (!/^(LI|UL|OL)$/.test(host.tagName)) continue;
    const below: Element[] = []; for (let n = li.nextElementSibling; n; n = n.nextElementSibling) below.push(n);
    if (below.some((n) => !n.matches('.pg-gap'))) {
      const last = li.lastElementChild; // mục đã có danh sách con: nối các mục phía dưới vào cuối danh sách con ấy
      const q = last?.tagName === l.tagName ? last as HTMLElement : l.cloneNode(false) as HTMLElement;
      if (q !== last) { q.removeAttribute('id'); q.removeAttribute('data-ox'); q.removeAttribute('start'); q.style.removeProperty('--start'); if (!q.getAttribute('style')) q.removeAttribute('style'); li.appendChild(q); }
      q.append(...below);
    }
    (host.tagName === 'LI' ? host : l).after(li);
    if (!l.querySelector('li')) l.remove();
  }
  if (sp && s && sp[0].isConnected && sp[2].isConnected) s.setBaseAndExtent(sp[0], sp[1], sp[2], sp[3]);
  return true;
}
/** Đưa các đoạn văn vào danh sách mới, giữ căn lề, khoảng cách, kiểu của đoạn (lệnh của trình duyệt bỏ hết). Trả về false khi có khối
    không phải đoạn văn thường – để trình duyệt làm */
export function enlist(ps: HTMLElement[], tag: 'ul' | 'ol'): boolean {
  if (!ps.length || ps.some((p) => p.tagName !== 'P' || p.parentElement!.closest('li, .toc'))) return false;
  const s = window.getSelection(), sp = s?.rangeCount ? [s.anchorNode!, s.anchorOffset, s.focusNode!, s.focusOffset] as const : null, to = new Map<Node, HTMLElement>();
  let host: HTMLElement | null = null, last: Element | null = null, joined = false;
  for (const p of ps) {
    let pv = p.previousElementSibling; while (pv?.matches('.pg-gap')) pv = pv.previousElementSibling;
    // sát dưới một danh sách cùng loại: vào luôn danh sách ấy (số chạy tiếp); danh sách ngay dưới là phần còn lại của nó thì nối lại
    if (!host || pv !== host || !last) { joined = pv?.tagName.toLowerCase() === tag; if (joined) host = pv as HTMLElement; else { host = document.createElement(tag); p.before(host); } }
    const li = document.createElement('li'); for (const a of Array.from(p.attributes)) li.setAttribute(a.name, a.value);
    for (const k of ['margin-left', 'text-indent', '--hang', '--hgap']) li.style.removeProperty(k); if (!li.getAttribute('style')) li.removeAttribute('style'); delete li.dataset.nonum;
    li.append(...Array.from(p.childNodes)); host.appendChild(li); p.remove(); to.set(p, li); last = li;
  }
  const nx = host?.nextElementSibling;
  if (joined && nx?.tagName.toLowerCase() === tag && JSON.stringify(listSig((nx.cloneNode(false) as Element).outerHTML)) === JSON.stringify(listSig((host!.cloneNode(false) as Element).outerHTML))) { host!.append(...Array.from(nx.childNodes)); nx.remove(); }
  if (sp && s) { const a = to.get(sp[0]) ?? sp[0], z = to.get(sp[2]) ?? sp[2]; if (a.isConnected && z.isConnected) s.setBaseAndExtent(a, sp[1], z, sp[3]); }
  return true;
}
/** Đưa vùng chọn gồm nhiều khối (đoạn văn xen danh sách, đề mục, bảng) vào danh sách loại tag: đoạn văn thành mục, danh sách loại kia đổi loại,
    danh sách cùng loại giữ nguyên, đề mục đứng ngoài. Lệnh của trình duyệt mất hàng phút khi chọn cả tài liệu dài (27/12/2026, W129).
    Trả về mọi danh sách trong vùng chọn; null khi không có đoạn văn hay danh sách nào */
export function relist(bs: HTMLElement[], tag: 'ul' | 'ol'): { made: HTMLElement[]; had: HTMLElement[] } | null {
  const other = tag === 'ul' ? 'OL' : 'UL', T = tag.toUpperCase();
  const s = window.getSelection(), sp = s?.rangeCount ? [s.anchorNode!, s.anchorOffset, s.focusNode!, s.focusOffset] as const : null;
  const ps = bs.filter((b) => b.tagName === 'P' && !b.closest('li, .toc, [contenteditable="false"]')), lis = bs.filter((b) => b.tagName === 'LI');
  if (!ps.length && !lis.length) return null;
  const made = new Set<HTMLElement>(), had = new Set<HTMLElement>(), pick = new Set<Element>(lis);
  for (const li of lis) for (const x of Array.from(li.querySelectorAll('li'))) pick.add(x);
  for (const li of pick) {
    const l = li.parentElement as HTMLElement | null; if (!l) continue;
    if (l.tagName === T) { had.add(l); continue; }
    if (l.tagName !== other || made.has(l)) continue;
    // phần không chọn ở trên và dưới tách thành danh sách riêng, giữ loại cũ
    const kids = Array.from(l.children), a = kids.indexOf(li); let z = a; for (let k = a; k < kids.length; k++) if (pick.has(kids[k])) z = k;
    if (a > 0 && kids.slice(0, a).some((k) => k.tagName === 'LI')) { const up = l.cloneNode(false) as HTMLElement; up.append(...kids.slice(0, a)); l.before(up); l.removeAttribute('id'); }
    const low = kids.slice(z + 1);
    if (low.some((k) => k.tagName === 'LI')) {
      const dn = l.cloneNode(false) as HTMLElement; dn.removeAttribute('id'); dn.append(...low); l.after(dn);
      if (dn.tagName === 'OL') { const v = +(l.style.getPropertyValue('--start') || (parseInt(l.getAttribute('start') ?? '1', 10) || 1) - 1) + kids.slice(0, a).filter((k) => k.tagName === 'LI').length; dn.setAttribute('start', String(v + 1)); dn.style.setProperty('--start', String(v)); delete dn.dataset.cont; }
    }
    const n = document.createElement(tag);
    n.append(...Array.from(l.childNodes)); l.replaceWith(n); made.add(n);
    for (const k of Array.from(n.children) as HTMLElement[]) if (k.tagName === 'LI') { for (const at of Array.from(k.attributes)) if (/^(value|data-(lt|lh|wi|suff|sn|num|ilvl))$/.test(at.name)) k.removeAttribute(at.name); k.style.removeProperty('--wt'); if (!k.getAttribute('style')) k.removeAttribute('style'); }
  }
  if (sp && s && sp[0].isConnected && sp[2].isConnected) s.setBaseAndExtent(sp[0], sp[1], sp[2], sp[3]);
  if (ps.length) {
    const firsts = ps.map((p) => p.firstChild ?? p.appendChild(document.createElement('br')));
    if (enlist(ps, tag)) for (const n of firsts) { const l = n.parentElement?.closest<HTMLElement>('ul, ol'); if (l && !had.has(l)) made.add(l); }
  }
  return { made: [...made], had: [...had] };
}
/** Hạ một cấp các mục danh sách (nhiều mục): mỗi dãy mục liền nhau vào một danh sách con cùng loại đặt tại chỗ, như lệnh của trình duyệt */
export function indentLis(items: HTMLElement[]) {
  const s = window.getSelection(), sp = s?.rangeCount ? [s.anchorNode!, s.anchorOffset, s.focusNode!, s.focusOffset] as const : null;
  const set = new Set<Element>(items);
  for (const li of items) {
    if (li.tagName !== 'LI' || !set.has(li)) continue;
    const l = li.parentElement!, run: Element[] = []; for (let n: Element | null = li; n && (set.has(n) || n.matches('.pg-gap')); n = n.nextElementSibling) run.push(n);
    while (run[run.length - 1].matches('.pg-gap')) run.pop();
    const pv = li.previousElementSibling, nx = run[run.length - 1].nextElementSibling;
    const sub = pv?.tagName === l.tagName ? pv : document.createElement(l.tagName); if (sub !== pv) li.before(sub);
    sub.append(...run); run.forEach((x) => set.delete(x));
    if (nx?.tagName === l.tagName) { sub.append(...Array.from(nx.childNodes)); nx.remove(); }
  }
  if (sp && s && sp[0].isConnected && sp[2].isConnected) s.setBaseAndExtent(sp[0], sp[1], sp[2], sp[3]);
}
function intoList(b: HTMLElement, l: string[]): void {
  let host: Element | null = null; // danh sách ngay phía trên cùng loại thì nối vào
  const pv = b.previousElementSibling, nx = b.nextElementSibling;
  const same = (e: Element | null, h: string) => !!e && /^(UL|OL)$/.test(e.tagName) && JSON.stringify(listSig((e.cloneNode(false) as Element).outerHTML)) === JSON.stringify(listSig(h));
  l.forEach((h, i) => {
    const at: Element | null = i === 0 ? null : host!.lastElementChild?.tagName === 'LI' ? host!.lastElementChild : host;
    const cand: Element | null = i === 0 ? pv : at!.lastElementChild;
    if (same(cand, h)) { host = cand; return; }
    const e = unshell(h)[0]; e.removeAttribute('id');
    if (i === 0) b.before(e); else at!.appendChild(e);
    host = e;
  });
  host!.appendChild(b);
  const top = l.length === 1 ? host! as Element : null; // danh sách phía dưới là phần còn lại của cùng danh sách
  if (top && same(nx, l[0]) && top.nextElementSibling === nx) { top.append(...Array.from(nx!.childNodes)); nx!.remove(); }
}
/** Trả khối về định dạng đoạn cũ */
export function restorePara(b: HTMLElement): HTMLElement {
  const o = oldPara(b); clearPf(b); if (!o) return b;
  const cur = lists(b).map((e) => (e.cloneNode(false) as Element).outerHTML), chg = JSON.stringify(cur.map(listSig)) !== JSON.stringify((o.l ?? []).map(listSig));
  let e = b;
  if (chg) { // danh sách con của mục ở lại trong danh sách, ngay sau mục
    if (cur.length) { dropSub(b); outOfList(b); }
  }
  if (b.tagName.toLowerCase() !== o.t) { e = document.createElement(o.t); for (const a of Array.from(b.attributes)) if (a.name !== 'class' && a.name !== 'style' && !PATTR.includes(a.name)) e.setAttribute(a.name, a.value); e.append(...Array.from(b.childNodes)); b.replaceWith(e); }
  for (const k of PATTR) if (o.a?.[k] !== undefined) e.setAttribute(k, o.a[k]); else e.removeAttribute(k);
  if (o.c) e.className = o.c; else e.removeAttribute('class');
  if (o.s) e.setAttribute('style', o.s); else e.removeAttribute('style');
  if (chg && o.l) intoList(e, o.l);
  return e;
}

/* ---------- so hai bản, đánh dấu ---------- */
/** giữ các vùng chọn khi chuyển nút chữ vào khung mới (chuyển nút làm Range nhảy ra thẻ cha) */
function hold(n: Text, rs: Range[], fn: () => void) {
  const s = window.getSelection();
  const sp = s?.rangeCount && (s.anchorNode === n || s.focusNode === n) ? [s.anchorNode!, s.anchorOffset, s.focusNode!, s.focusOffset] as const : null;
  const rp = rs.filter((r) => r.startContainer === n || r.endContainer === n).map((r) => [r, r.startContainer, r.startOffset, r.endContainer, r.endOffset] as const);
  fn();
  for (const [r, a, i, z, j] of rp) { r.setStart(a, i); r.setEnd(z, j); }
  if (sp) s!.setBaseAndExtent(...sp);
}
const unwrapFc = (fc: Element, rs: Range[]) => { for (const k of Array.from(fc.childNodes)) { const f = () => { fc.before(k); }; if (k.nodeType === 3) hold(k as Text, rs, f); else f(); } fc.remove(); };
function markRuns(old: HTMLElement, b: HTMLElement, w: Who, rs: Range[]): boolean {
  const ot = texts(old), nt = texts(b); if (!ot.length || !nt.length) return false;
  if (ot.map((t) => t.data).join('') !== nt.map((t) => t.data).join('')) return false;
  // cỡ/phông ở thẻ đoạn tính vào định dạng chữ khi đoạn vẫn cùng loại, cùng kiểu
  const same = old.tagName === b.tagName && old.className === b.className && old.dataset.ps === b.dataset.ps;
  const f0 = same ? foldFmt([old]) : {}, f1 = same ? foldFmt([b]) : {};
  const segs: { to: number; ch: HTMLElement[]; key: string }[] = []; let at = 0;
  for (const t of ot) { at += t.data.length; const ch = chainOf(t, old); segs.push({ to: at, ch, key: keyOf(foldFmt(ch, f0)) }); }
  let p = 0, i = 0, did = false;
  for (const t0 of nt) {
    let t = t0; const key = keyOf(foldFmt(chainOf(t0, b), f1));
    for (let end = p + t0.data.length; p < end;) {
      while (segs[i].to <= p) i++;
      // gộp các khúc cũ liền nhau cùng định dạng
      let j = i; while (segs[j].to < end && segs[j + 1].key === segs[i].key) j++;
      const n = Math.min(end, segs[j].to) - p, sg = segs[i]; p += n;
      const rest = n < t.length ? t.splitText(n) : null;
      if (sg.key !== key && !t.parentElement!.closest('del.tc') && !own(t.parentElement!.closest('ins.tc'), w)) {
        let fc = t.parentElement!.closest<HTMLElement>('.fc'); did = true;
        if (fc && b.contains(fc) && (texts(fc).length > 1 || fc.querySelector(ATOM))) { // dấu cũ phủ nhiều khúc: chia cho từng khúc
          for (const x of texts(fc)) { const c = fc.cloneNode(false); hold(x, rs, () => { x.before(c); c.appendChild(x); }); }
          unwrapFc(fc, rs); fc = t.parentElement!.closest('.fc');
        }
        if (fc && b.contains(fc)) { if (keyOf(foldFmt(unshell(fc.dataset.fo ?? ''), f0)) === key) unwrapFc(fc, rs); }
        else { const c = document.createElement('span'); c.className = 'fc ' + w.cls; c.dataset.author = w.author; c.dataset.time = w.time; c.dataset.fo = shell(sg.ch); hold(t, rs, () => { t.before(c); c.appendChild(t); }); }
      }
      if (rest) t = rest;
    }
  }
  return did;
}
function markPara(old: HTMLElement, now: HTMLElement, b: HTMLElement, w: Who): boolean {
  if (/^(TD|TH)$/.test(b.tagName) || (b.dataset.pm === 'ins' && (b.dataset.pma ?? '') === w.author)) return false;
  const a = paraOf(old), k = paraKey(paraOf(now)); if (paraKey(a) === k) return false;
  const o = oldPara(b);
  if (o) { if (paraKey(o) !== k) return false; clearPf(b); return true; }
  b.dataset.pf = JSON.stringify(a); b.dataset.pfa = w.author; b.dataset.pft = w.time; return true;
}
const rowsIn = (els: Element[]) => els.flatMap((e) => Array.from(e.querySelectorAll('tr'))).filter((r) => !r.matches('.pg-gap') && !r.closest('.pg-gap')) as HTMLTableRowElement[];
const rowText = (r: Element) => { const c = r.cloneNode(true) as Element; c.querySelectorAll('.pg-gap').forEach((x) => x.remove()); return c.textContent ?? ''; };
/** hàng mới: số hàng tăng, hàng khác chỗ liền nhau và chưa có chữ (hoặc chữ đều là chữ thêm) */
function markRows(old: Element[], els: Element[], w: Who): boolean {
  const a = rowsIn(old), z = rowsIn(els), k = z.length - a.length; if (k <= 0) return false;
  const ta = a.map(rowText), tz = z.map(rowText); let p = 0; while (p < a.length && ta[p] === tz[p]) p++;
  let q = 0; while (q < a.length - p && ta[a.length - 1 - q] === tz[z.length - 1 - q]) q++;
  if (z.length - p - q !== k) return false;
  let did = false;
  for (const r of z.slice(p, p + k)) {
    const c = r.cloneNode(true) as Element; c.querySelectorAll('ins.tc').forEach((x) => x.remove());
    if ((c.textContent ?? '').trim() || c.querySelector('img') || r.dataset.rv) continue;
    r.dataset.rv = 'ins'; r.dataset.rva = w.author; r.dataset.rvt = w.time; did = true;
  }
  return did;
}
/** So phần vừa đổi (HTML trước, HTML sau, khối đang hiện) và đánh dấu. Trả về true khi có thêm hoặc bớt dấu */
export function trackFormats(oldHtml: string[], newHtml: string[], els: Element[], w: Who, ranges: Range[] = []): boolean {
  const dom = (h: string[]) => { const t = document.createElement('template'); t.innerHTML = h.join(''); return Array.from(t.content.children); };
  const oe = dom(oldHtml), ne = dom(newHtml);
  let did = markRows(oe, els, w);
  const a = leaves(oe), z = leaves(ne), live = leaves(els);
  if (a.length !== z.length || z.length !== live.length) return did;
  for (let i = 0; i < a.length; i++) {
    if (a[i].outerHTML === z[i].outerHTML && lists(a[i]).map((e) => e.tagName).join() === lists(z[i]).map((e) => e.tagName).join()) continue;
    if (texts(a[i]).map((t) => t.data).join('') !== texts(z[i]).map((t) => t.data).join('')) continue;
    if (markRuns(a[i], live[i], w, ranges)) did = true;
    if (markPara(a[i], z[i], live[i], w)) did = true;
  }
  return did;
}

/* ---------- chấp nhận / từ chối ---------- */
/** Trả chữ trong dấu về định dạng cũ */
export function restoreRun(fc: HTMLElement) {
  const b = fc.closest(LEAF); const ch = unshell(fc.dataset.fo ?? '');
  // tách mọi khung quanh dấu để chỉ còn chữ này nằm trong
  for (let p = fc.parentElement; p && p !== b && b; p = p.parentElement) {
    let x: Node = fc; while (x.parentNode !== p) x = x.parentNode!;
    const cut = (ns: ChildNode[], before: boolean) => { if (!ns.length) return; const c = p!.cloneNode(false) as Element; c.removeAttribute('id'); c.append(...ns); if (before) p!.before(c); else p!.after(c); };
    const ks = Array.from(p.childNodes), i = ks.indexOf(x as ChildNode); cut(ks.slice(0, i), true); cut(ks.slice(i + 1), false);
  }
  for (let p = fc.parentElement; p && p !== b;) { const q: HTMLElement | null = p.parentElement; if (!p.matches(KEEP)) p.replaceWith(...Array.from(p.childNodes)); p = q; }
  // định dạng nằm trong dấu (lệnh sau bọc thêm bên trong)
  for (const e of Array.from(fc.querySelectorAll('*')).reverse()) if (!e.matches(KEEP) && !e.closest(ATOM) && e.tagName !== 'BR') e.replaceWith(...Array.from(e.childNodes));
  const ks = Array.from(fc.childNodes);
  if (ch.length) { ch[ch.length - 1].append(...ks); fc.replaceWith(ch[0]); } else fc.replaceWith(...ks);
}
/** Chấp nhận/Từ chối dấu định dạng và hàng bảng */
export function resolveFmt(el: HTMLElement, k: 'fc' | 'pf' | 'row', accept: boolean) {
  if (!el.isConnected) return;
  if (k === 'fc') { const b = el.closest(LEAF); if (accept) el.replaceWith(...Array.from(el.childNodes)); else restoreRun(el); b?.normalize(); return; }
  if (k === 'pf') { if (accept) clearPf(el); else restorePara(el); return; }
  const ins = el.dataset.rv === 'ins'; if (!el.dataset.rv) return;
  if (ins === accept) clearRv(el);
  else { const t = el.closest('table')!; const i = Array.from(t.rows).filter((r) => !r.classList.contains('pg-gap')).indexOf(el as HTMLTableRowElement); if (i >= 0) deleteRows(t, [i]); }
}
export const clearRv = (r: HTMLElement) => { delete r.dataset.rv; delete r.dataset.rva; delete r.dataset.rvt; };
/** bỏ mọi dấu định dạng/hàng trong mảnh sắp dán (chữ dán vào là chữ mới) */
export function stripFmtMarks(root: ParentNode) {
  root.querySelectorAll('.fc').forEach((e) => e.replaceWith(...Array.from(e.childNodes)));
  root.querySelectorAll<HTMLElement>('[data-pf]').forEach(clearPf); root.querySelectorAll<HTMLElement>('[data-rv]').forEach(clearRv);
}

/** Thẻ đoạn mở từ tệp mang cỡ nhỏ nhất của chữ trong đoạn (docx-read). Đổi cỡ chữ xong thì cỡ ấy cũ, dòng thấp/cao hơn vài phần mười px so
    với khi mở lại tệp → tính lại khi mọi chữ đều có cỡ riêng (chữ có dấu theo dõi: ghi rõ cỡ cũ vào dấu, từ chối vẫn về đúng cỡ) */
export function fixStrut(els: Element[]): boolean {
  let did = false;
  const pt = (e: HTMLElement) => parseFloat(getComputedStyle(e).fontSize) * 0.75, list: { p: HTMLElement; mn: number; was: string; base: number }[] = [];
  for (const p of els.flatMap((e) => [e, ...Array.from(e.querySelectorAll('p'))]) as HTMLElement[]) {
    if (p.tagName !== 'P' || !p.style.fontSize || p.closest('.pg-gap, .toc')) continue;
    const ts = texts(p).filter((t) => t.data.replace(/\u200b/g, '')); if (!ts.length) continue;
    let mn = Infinity, all = true;
    for (const t of ts) { let e = t.parentElement; while (e && e !== p && !e.style.fontSize) e = e.parentElement; if (!e || e === p) { all = false; break; } mn = Math.min(mn, pt(e)); }
    if (all) list.push({ p, mn, was: p.style.fontSize, base: 0 });
  }
  // từng pha cho cả loạt: bỏ cỡ cũ, đọc cỡ của kiểu, ghi cỡ mới (làm trọn từng đoạn thì cỡ chữ cả tệp 176 trang trên Safari mất thêm 4 giây)
  list.forEach((x) => { x.p.style.fontSize = ''; });
  list.forEach((x) => { x.base = pt(x.p); });
  for (const { p, mn, was, base } of list) {
    const mk = +(/<w:sz w:val="(\d+)"/.exec(p.dataset.mrpr ?? '')?.[1] ?? 0) / 2 || base, v = Math.min(mn, mk) < base - 0.01 ? Math.min(mn, mk) : mn; // cùng luật với docx-read: dấu đoạn không nhỏ hơn cỡ kiểu thì lấy cỡ nhỏ nhất của chữ
    if (Math.abs(v - base) > 0.01) p.style.fontSize = Math.round(v * 100) / 100 + 'pt'; // lớn hơn cỡ của kiểu (chữ và dấu đoạn 14, kiểu 12) cũng phải ghi, như khi mở tệp
    if (p.style.fontSize !== was) {
      did = true;
      p.querySelectorAll<HTMLElement>('.fc').forEach((f) => { const fo = f.dataset.fo ?? ''; if (!unshell(fo).some((e) => e.style.fontSize)) f.dataset.fo = `<span style="font-size: ${was};">${fo}</span>`; });
    }
    if (!p.getAttribute('style')) p.removeAttribute('style');
  }
  return did;
}

/* ---------- mô tả ---------- */
export function describeRun(fc: HTMLElement): string {
  const b = fc.closest(LEAF), t = texts(fc)[0]; const o = foldFmt(unshell(fc.dataset.fo ?? '')), n = t && b ? foldFmt(chainOf(t, b)) : {}; const d: string[] = [];
  const bit = (k: keyof RunFmt, s: string) => { if (!!o[k] !== !!n[k]) d.push(n[k] ? s : 'Không ' + s.toLowerCase()); };
  if (n.rStyle !== o.rStyle) d.push(n.rStyle ? `Kiểu ${n.rStyle}` : 'Bỏ kiểu ký tự');
  if (n.font !== o.font) d.push(n.font ?? 'Phông của kiểu'); if (n.size !== o.size) d.push(n.size ? `${String(n.size).replace('.', ',')} pt` : 'Cỡ của kiểu');
  bit('b', 'Đậm'); bit('i', 'Nghiêng'); bit('u', 'Gạch chân'); bit('s', 'Gạch ngang'); bit('sub', 'Chỉ số dưới'); bit('sup', 'Chỉ số trên'); bit('caps', 'Chữ hoa toàn bộ'); bit('sc', 'Chữ hoa nhỏ'); bit('hidden', 'Ẩn');
  if (o.u && n.u && o.uv !== n.uv) d.push('Kiểu gạch chân');
  if (n.color !== o.color) d.push(n.color ? `Màu chữ #${n.color}` : 'Màu chữ tự động'); if (n.bg !== o.bg || n.hl !== o.hl) d.push(n.bg || n.hl ? 'Tô sáng' : 'Không tô sáng'); if (n.ls !== o.ls) d.push('Giãn ký tự');
  return d.join(', ') || 'Phông chữ';
}
export function describePara(b: HTMLElement, styleName: (el: HTMLElement) => string): string {
  const o = oldPara(b); if (!o) return 'Đoạn'; const e = mk(o), d: string[] = [];
  const nb = styleName(b); if (styleName(e) !== nb) d.push(`Kiểu ${nb}`);
  const ls = lists(b); if (JSON.stringify(ls.map((x) => listSig((x.cloneNode(false) as Element).outerHTML))) !== JSON.stringify((o.l ?? []).map(listSig))) d.push(!ls.length ? 'Bỏ danh sách' : ls.length !== (o.l?.length ?? 0) && o.l?.length ? `Cấp ${ls.length} của danh sách` : ls[ls.length - 1].tagName === 'UL' ? 'Dấu đầu dòng' : 'Đánh số');
  const df = (...k: string[]) => k.some((x) => e.style.getPropertyValue(x) !== b.style.getPropertyValue(x));
  if (df('text-align')) d.push(({ center: 'Căn giữa', right: 'Căn phải', justify: 'Căn đều', left: 'Căn trái' } as Record<string, string>)[b.style.textAlign] ?? 'Căn lề của kiểu');
  if (df('margin-left', 'margin-right', 'text-indent')) d.push('Thụt lề'); if (df('margin-top', 'margin-bottom')) d.push('Khoảng cách đoạn'); if (df('line-height')) d.push('Giãn dòng');
  if (df('border-top-style', 'border-left-style', 'border-bottom-style', 'border-right-style', 'border-top-width')) d.push('Viền'); if (df('background-color')) d.push('Tô nền');
  if ((o.a?.['data-tabs'] ?? null) !== b.getAttribute('data-tabs')) d.push('Điểm dừng tab');
  if (['data-keep', 'data-pbb', 'data-wc'].some((k) => (o.a?.[k] ?? null) !== b.getAttribute(k))) d.push('Ngắt dòng và trang');
  return d.join(', ') || 'Định dạng đoạn';
}
