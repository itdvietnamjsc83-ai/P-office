/* Đếm từ, ký tự, đoạn như Word: không tính dấu đoạn, số thứ tự tự động, phần tử dựng cho màn hình (khối chia trang, hàng tiêu đề lặp). */
export interface TextCount { words: number; chars: number; charsSp: number; paras: number }
const SKIP = '.pg-gap, .pg-ovl, .pg-und, .ln-layer, .obj-layer, sup.fnref, svg, style, .brk';
const BLK = 'p, h1, h2, h3, h4, h5, h6, li, td, th, .toc-row, .biblio-h, .biblio-e, .wsh-tx';
export function countText(roots: (HTMLElement | null | undefined)[], notes: string[]): TextCount {
  const t: TextCount = { words: 0, chars: 0, charsSp: 0, paras: 0 };
  const add = (s: string) => {
    const v = s.replace(/[\u200b\ufeff\u00ad]/g, ''); if (!v.trim()) { t.charsSp += v.replace(/\n/g, '').length; return; }
    t.paras++; t.words += (v.match(/[^\s\u00a0]+/g) ?? []).length; t.charsSp += v.replace(/\n/g, '').length; t.chars += v.replace(/[\s\u00a0]/g, '').length;
  };
  for (const root of roots) {
    if (!root) continue;
    // gộp chữ theo đoạn: chữ thuộc khối gần nhất, xuống dòng mềm tách từ
    let cur: Element | null = null, buf = '';
    const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, { acceptNode: (n) => (n.nodeType === 1 && (n as Element).matches(SKIP) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT) });
    for (let n = tw.nextNode(); n; n = tw.nextNode()) {
      if (n.nodeType === 1) { if ((n as Element).tagName === 'BR') buf += '\n'; continue; }
      const b = n.parentElement!.closest(BLK) ?? root;
      if (b !== cur) { if (cur && buf) add(buf); buf = ''; cur = b; }
      buf += (n as Text).data;
    }
    if (cur && buf) add(buf);
  }
  for (const h of notes) { const d = document.createElement('div'); d.innerHTML = h; if (d.textContent) add(d.textContent); }
  return t;
}

/** số dòng đang hiện (đoạn trống không tính như Word); rg: chỉ đếm phần nằm trong vùng chọn */
export function countLines(roots: (HTMLElement | null | undefined)[], rg?: Range | null): number {
  let n = 0; const r = document.createRange();
  for (const root of roots) {
    if (!root) continue;
    let cur: Element | null = null, bottom = -1, left = 0;
    const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, { acceptNode: (x) => (x.nodeType === 1 ? ((x as Element).matches(SKIP) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_SKIP) : NodeFilter.FILTER_ACCEPT) });
    for (let x = tw.nextNode() as Text | null; x; x = tw.nextNode() as Text | null) {
      if (!x.data.trim() || (rg && !rg.intersectsNode(x))) continue;
      const b = x.parentElement!.closest(BLK) ?? root; if (b !== cur) { cur = b; bottom = -1; }
      const a = rg && rg.startContainer === x ? rg.startOffset : 0, z = rg && rg.endContainer === x ? rg.endOffset : x.length;
      if (a >= z) continue;
      r.setStart(x, a); r.setEnd(x, z);
      for (const q of r.getClientRects()) {
        if (q.width < 0.5) continue;
        const mid = (q.top + q.bottom) / 2;
        if (bottom < 0 || mid > bottom || q.right < left - 4 && q.top > bottom - q.height / 2 || mid < bottom - 4 * q.height) { n++; bottom = q.bottom; } else bottom = Math.max(bottom, q.bottom);
        left = q.left;
      }
    }
  }
  return n;
}
