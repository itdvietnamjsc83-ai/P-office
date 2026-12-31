/* Con trỏ gõ chữ của Writer (31/12/2026 20:30, W178): nét đen đậm dày 2 điểm ảnh, chớp tắt dứt khoát. Con trỏ của trình duyệt trên Mac chỉ dày một điểm ảnh
   và mờ dần khi nhấp nháy nên khó thấy, nhất là trong ô trống. Con trỏ gốc được giấu bằng CSS (.own-caret), nét ở đây chỉ để nhìn: nằm ngoài vùng soạn thảo,
   không vào tệp, không vào bản in. Chữ sáng màu trên nền tối thì con trỏ theo màu chữ; chữ vàng, chữ sáng trên nền trắng vẫn dùng nét đen (KB-005). Bản di động dùng con trỏ và tay cầm của hệ thống. */
import { isTouchApp } from '../../shell/formfactor';

const EDIT = '[contenteditable="true"], [contenteditable=""], [contenteditable="plaintext-only"]';
type Box = { x: number; y: number; h: number; flat?: number };
const rng = (a: Node, i: number, b: Node, j: number): DOMRect[] => { const r = document.createRange(); try { r.setStart(a, i); r.setEnd(b, j); } catch { return []; } return Array.from(r.getClientRects()).filter((q) => q.height > 0 || q.width > 0); };
const elOf = (n: Node) => (n.nodeType === 1 ? (n as HTMLElement) : n.parentElement);

/** chữ đứng ngay trước điểm; dấu cách nuốt ở cuối dòng (rộng 0, trình duyệt tính sang dòng dưới) thì lấy chữ trước nó, kể cả ở đoạn chữ liền trước */
function before(t: Text, o: number): DOMRect | undefined {
  let n: Text | null = t, i = o; const blk = t.parentElement?.closest('p, li, h1, h2, h3, h4, h5, h6, td, blockquote, div'); let first: DOMRect | undefined;
  for (let k = 0; n && k < 4; k++) {
    if (i <= 0) { if (!blk) break; const w: TreeWalker = document.createTreeWalker(blk, 4); w.currentNode = n; n = w.previousNode() as Text | null; i = n?.length ?? 0; if (!i) continue; }
    const q = rng(n!, i - 1, n!, i)[0]; first ??= q; if (q && q.width > 0) return q; if (q && !/\s/.test(n!.data[i - 1])) break; i--;
  }
  return first;
}
/** chữ đứng ngay sau điểm, kể cả ở đoạn chữ liền sau trong cùng đoạn văn; sp: là dấu cách */
function after(t: Text, o: number): { q: DOMRect; sp: boolean } | undefined {
  let n: Text | null = t, i = o; const blk = t.parentElement?.closest('p, li, h1, h2, h3, h4, h5, h6, td, blockquote, div');
  while (n && i >= n.length) { if (!blk) return undefined; const w: TreeWalker = document.createTreeWalker(blk, 4); w.currentNode = n; n = w.nextNode() as Text | null; i = 0; }
  const q = n ? rng(n, i, n, i + 1)[0] : undefined; return q ? { q, sp: /\s/.test(n!.data[i]) } : undefined;
}
/** chỗ đứng của con trỏ; at: các chỗ có thể khi điểm nằm đúng chỗ xuống dòng tự động (cuối dòng trên, đầu dòng dưới) */
function places(n: Node, o: number): Box[] {
  if (n.nodeType === 3) {
    const t = n as Text, bf = before(t, o), nz = after(t, o), af = nz && !(bf && nz.sp && !nz.q.width) ? nz.q : undefined;
    const B = bf && { x: bf.right, y: bf.top, h: bf.height }, A = af && { x: af.left, y: af.top, h: af.height };
    // chỗ xuống dòng tự động: chữ sau nằm dòng dưới VÀ lùi về bên trái; chỉ số trên, dưới (H₂O, m²) lệch cao thấp nhưng vẫn liền bên phải thì không phải
    if (B && A && Math.abs(B.y - A.y) > Math.min(B.h, A.h) / 2 && A.x < B.x - 1) return [B, A];
    const c = rng(t, o, t, o).pop(); if (c) return c.width > c.height ? [{ x: c.left, y: c.top, h: c.height, flat: c.width }] : [{ x: c.left, y: c.top, h: c.height }];
    if (A || B) return [(A ?? B)!];
  } else {
    const kids = n.childNodes, nx = kids[o], pv = kids[o - 1];
    const deep = (k: Node | undefined, end: boolean): Node | undefined => { while (k && k.nodeType === 1 && (k as Element).tagName !== 'BR' && (k as HTMLElement).contentEditable !== 'false' && k.childNodes.length) k = end ? k.lastChild! : k.firstChild!; return k; };
    for (const [k0, end] of [[nx, false], [pv, true]] as const) {
      const k = deep(k0, end); if (!k) continue;
      if (k.nodeType === 3) { const p = (k as Text).length ? places(k, end ? (k as Text).length : 0) : []; if (p.length) return [p[p.length - 1]]; continue; }
      const q = k.nodeType === 1 && k.parentNode ? rng(k.parentNode, Array.prototype.indexOf.call(k.parentNode.childNodes, k), k.parentNode, Array.prototype.indexOf.call(k.parentNode.childNodes, k) + 1)[0] ?? (k as Element).getBoundingClientRect() : null;
      if (q && q.height > 0) { const br = (k as Element).tagName === 'BR', f = (parseFloat(getComputedStyle(elOf(k.parentNode!)!).fontSize) || 16) * 1.25, h = br ? q.height : Math.min(q.height, f); return [{ x: end && !br ? q.right : q.left, y: q.bottom - h, h }]; }
    }
  }
  // đoạn trống không đo được dòng: theo khung và cách căn của đoạn
  const e = elOf(n); if (!e) return []; const b = e.getBoundingClientRect(), s = getComputedStyle(e), l = b.left + (parseFloat(s.paddingLeft) || 0), r = b.right - (parseFloat(s.paddingRight) || 0), h = Math.min(b.height, (parseFloat(s.fontSize) || 16) * 1.25);
  return h > 0 ? [{ x: s.textAlign === 'center' ? (l + r) / 2 : s.textAlign === 'right' || s.textAlign === 'end' ? r : l, y: b.top + (parseFloat(s.paddingTop) || 0), h }] : [];
}
/** nền thật phía sau chữ (bỏ qua lớp trong suốt), dùng để chọn màu con trỏ */
const bgOf = (e: Element | null): string => { for (let x = e; x; x = x.parentElement) { const b = getComputedStyle(x).backgroundColor; if (b && !/rgba\(\d+, \d+, \d+, 0\)|transparent/.test(b)) return b; } return 'rgb(255, 255, 255)'; };
const lum = (c: string) => { const m = c.match(/[\d.]+/g)?.map(Number) ?? [0, 0, 0]; return (0.299 * m[0] + 0.587 * m[1] + 0.114 * m[2]) / 255; };

let users = 0, stop: (() => void) | null = null;
/** bật con trỏ đậm cho mọi vùng soạn thảo của Writer trong cửa sổ; gọi hàm trả về khi đóng */
export function installCaret(): () => void {
  if (isTouchApp()) return () => undefined;
  users++; stop ??= start();
  return () => { if (--users === 0) { stop?.(); stop = null; } };
}
function start(): () => void {
  const root = document.documentElement, bar = document.createElement('div'); bar.className = 'po-caret'; bar.setAttribute('aria-hidden', 'true'); root.classList.add('own-caret');
  let raf = 0, till = 0, key = '', hint: { k: 'end' | 'mouse' | 'vert' | ''; y: number } = { k: '', y: 0 }, last: Box | null = null, node: Node | null = null, off = -1, picked = 0;
  const hide = () => { if (key) { key = ''; bar.style.display = 'none'; } last = null; };
  const draw = () => {
    const s = window.getSelection(), n = s?.focusNode ?? null, ae = document.activeElement;
    const ed = n && s!.isCollapsed ? elOf(n)?.closest<HTMLElement>(EDIT) : null, host = ed?.closest<HTMLElement>('.writer-scroll');
    if (!n || !ed || !host || !ae || !(ae === ed || ae.contains(ed) || ed.contains(ae)) || /^(INPUT|TEXTAREA|SELECT)$/.test(ae.tagName) || !document.hasFocus() || host.classList.contains('pp-mode') || elOf(n)?.closest('table')?.querySelector('.tsel') || (host.querySelector('.obj-layer .obj-box') && !elOf(n)?.closest('.wsh-tx'))) { hide(); return; } // đang chọn cả hình: không có con trỏ chữ
    const l = places(n, s!.focusOffset); if (!l.length) { hide(); return; }
    if (n !== node || s!.focusOffset !== off) {
      node = n; off = s!.focusOffset; picked = l.length - 1;
      if (l.length > 1) picked = hint.k === 'end' ? 0 : hint.k === 'mouse' ? (hint.y < l[1].y ? 0 : 1) : hint.k === 'vert' && last ? (Math.abs(l[0].x - last.x) < Math.abs(l[1].x - last.x) ? 0 : 1) : 1;
    }
    const b = l[Math.min(picked, l.length - 1)], hr = host.getBoundingClientRect(), x = b.x - hr.left - host.clientLeft + host.scrollLeft, y = b.y - hr.top - host.clientTop + host.scrollTop;
    const col = getComputedStyle(elOf(n)!).color, c = lum(col) > 0.72 && lum(bgOf(elOf(n))) < 0.45 ? col : '#000', k = [x.toFixed(1), y.toFixed(1), b.h.toFixed(1), b.flat ?? '', c].join();
    last = b; if (bar.parentElement !== host) host.appendChild(bar);
    if (k === key) return; key = k;
    bar.style.cssText = `left:${(x - (b.flat ? 0 : 1)).toFixed(2)}px;top:${y.toFixed(2)}px;width:${b.flat ? b.flat.toFixed(1) : 2}px;height:${b.flat ? 2 : b.h.toFixed(2)}px;background:${c}`;
    bar.getAnimations().forEach((a) => { a.currentTime = 0; }); // vừa gõ, vừa dời: hiện ngay, không chớp
  };
  const tick = () => { raf = 0; draw(); if (performance.now() < till) raf = requestAnimationFrame(tick); };
  // trang được dàn lại sau khi gõ: bám theo thêm nửa giây; sau đó thỉnh thoảng đối chiếu lại
  const go = () => { till = performance.now() + 500; if (!raf) raf = requestAnimationFrame(tick); };
  const onKey = (e: KeyboardEvent) => { hint = { k: e.key === 'End' || (e.metaKey && e.key === 'ArrowRight') || (e.ctrlKey && e.key === 'e' && /Mac/.test(navigator.platform)) ? 'end' : e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key.startsWith('Page') ? 'vert' : '', y: 0 }; off = -1; go(); };
  const onDown = (e: PointerEvent) => { hint = { k: 'mouse', y: e.clientY }; off = -1; go(); };
  const ev: [EventTarget, string, EventListener][] = [[document, 'selectionchange', go], [document, 'input', go], [document, 'keydown', onKey as EventListener], [document, 'pointerdown', onDown as EventListener], [document, 'pointerup', go], [document, 'focusin', go], [document, 'focusout', go], [document, 'compositionupdate', go], [window, 'focus', go], [window, 'blur', go], [window, 'resize', go]];
  ev.forEach(([t, n, f]) => t.addEventListener(n, f, true)); const iv = window.setInterval(() => { if (key || document.activeElement?.closest?.('.writer-scroll')) draw(); }, 300); go();
  return () => { ev.forEach(([t, n, f]) => t.removeEventListener(n, f, true)); clearInterval(iv); cancelAnimationFrame(raf); bar.remove(); root.classList.remove('own-caret'); };
}
