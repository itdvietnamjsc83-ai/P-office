/* Đoạn có nền (hoặc viền hai bên) vắt qua trang (W162, 29/12/2026): trình duyệt tô nền cả hộp đoạn nên nền phủ luôn chân trang, khe giữa hai tờ giấy và đầu trang sau.
   Word chỉ tô phần chữ ở mỗi trang. Đoạn vắt trang được đánh dấu data-cut (giữ màu nền thật), CSS tắt nền và viền của chính nó, còn từng phần được vẽ ở lớp .pg-und
   nằm DƯỚI chữ, ngoài vùng soạn thảo: không vào tệp, không vào Hoàn tác. Dựng lại sau mỗi lần chia trang. */
const NONE = /^(transparent|rgba\([^)]*, 0\))$/;
const SIDES = ['top', 'right', 'bottom', 'left'] as const;
/** màu nền thật của khối, kể cả khi đang vẽ bằng lớp dưới chữ */
export const bgOf = (e: HTMLElement) => e.dataset.cut || getComputedStyle(e).backgroundColor;

export function clearShadeCut(ed: HTMLElement) {
  ed.querySelectorAll('[data-cut]').forEach((e) => e.removeAttribute('data-cut'));
  ed.parentElement?.querySelectorAll(':scope > .pg-und').forEach((e) => e.remove());
}

export function cutShade(flow: HTMLElement, ed: HTMLElement) {
  const old = flow.querySelector<HTMLElement>(':scope > .pg-und');
  ed.querySelectorAll('[data-cut]').forEach((e) => e.removeAttribute('data-cut'));
  const own = new Map<HTMLElement, HTMLElement[]>();
  // trong bảng: mặt nạ của tableOverlay đã che; vùng nhiều cột: khoảng sang trang cắt ngang cả vùng
  ed.querySelectorAll<HTMLElement>('span.pg-gap:not(.pg-mir)').forEach((g) => {
    if (g.closest('td, th, .cols, .wsh, .toc')) return;
    for (let e = g.parentElement; e && e !== ed; e = e.parentElement) if (/^(P|LI|H[1-6]|DIV|BLOCKQUOTE|PRE|UL|OL)$/.test(e.tagName)) { const l = own.get(e); if (l) l.push(g); else own.set(e, [g]); }
  });
  const parts: HTMLElement[] = [], marks: [HTMLElement, string][] = [];
  if (own.size) {
    const fr = flow.getBoundingClientRect(), z = fr.width / (flow.offsetWidth || 1) || 1;
    own.forEach((gaps, e) => {
      const cs = getComputedStyle(e), bg = cs.backgroundColor, fill = !NONE.test(bg);
      const bw = Object.fromEntries(SIDES.map((k) => [k, parseFloat(cs.getPropertyValue(`border-${k}-width`)) || 0]));
      if (!fill && !bw.left && !bw.right) return;
      const q = e.getBoundingClientRect(); if (!q.height) return;
      const gr = gaps.map((g) => g.getBoundingClientRect()).filter((r) => r.height > 1).sort((a, b) => a.top - b.top); if (!gr.length) return;
      const ys = [q.top, ...gr.flatMap((r) => [r.top, r.bottom]), q.bottom], n = gr.length;
      for (let i = 0; i <= n; i++) {
        const a = ys[2 * i], b = ys[2 * i + 1]; if (b - a < 0.5) continue;
        const d = document.createElement('div');
        d.style.cssText = `position:absolute;box-sizing:border-box;margin:0;padding:0;left:${((q.left - fr.left) / z).toFixed(2)}px;top:${((a - fr.top) / z).toFixed(2)}px;width:${(q.width / z).toFixed(2)}px;height:${((b - a) / z).toFixed(2)}px;` + (fill ? `background-color:${bg};` : '')
          + SIDES.map((k) => ((k === 'top' && i) || (k === 'bottom' && i < n) ? `border-${k}:0 none!important;` : bw[k] ? `border-${k}:${bw[k]}px ${cs.getPropertyValue(`border-${k}-style`)} ${cs.getPropertyValue(`border-${k}-color`)};` : '')).join('');
        if (e.dataset.bxi) d.dataset.bxi = e.dataset.bxi; // khung chung, nét ghép (para-box.ts)
        parts.push(d);
      }
      marks.push([e, bg]);
    });
  }
  if (!parts.length) { old?.remove(); return; }
  marks.forEach(([e, bg]) => { e.dataset.cut = bg; });
  const und = old ?? document.createElement('div');
  if (!old) { und.className = 'ed pg-und'; und.contentEditable = 'false'; und.setAttribute('aria-hidden', 'true'); }
  und.replaceChildren(...parts);
  if (!old) flow.insertBefore(und, flow.firstChild);
}
