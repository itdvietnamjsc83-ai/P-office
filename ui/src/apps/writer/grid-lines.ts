/* Đường lưới mờ của Writer (28/12/2026): cạnh bảng không kẻ viền, vạch ranh giới giữa các đoạn, khung vùng soạn thảo vẽ bằng MỘT nét chấm dày đúng một điểm
   ảnh màn hình (một chấm, một hở) như Word. Trước đây mỗi ô tự vẽ khung quanh mình nên giữa hai ô có hai nét sát nhau, phóng to hay màn
   hình 125–150 % thì nhòe. Lớp vẽ nằm trong vùng cuộn, ngoài tài liệu: không vào tệp, không in, không làm hàng cao thêm. Chỉ vẽ quanh vùng
   đang xem nên không phụ thuộc độ dài tài liệu. */

export type Seg = [number, number];
type Line = { grid: Seg[]; solid: Seg[] };
export type Lines = Map<number, Line>;
type Box = { l: number; t: number; r: number; b: number };

/** Hợp các đoạn chồng hoặc chạm nhau (hở tối đa gap) */
export function union(list: Seg[], gap = 1): Seg[] {
  const out: Seg[] = [];
  for (const [a, b] of [...list].sort((x, y) => x[0] - y[0])) { const c = out[out.length - 1]; if (c && a <= c[1] + gap) c[1] = Math.max(c[1], b); else out.push([a, b]); }
  return out;
}
/** Phần của list không nằm trong cut (cut đã hợp, xếp tăng dần) */
export function minus(list: Seg[], cut: Seg[]): Seg[] {
  let out = list;
  for (const [a, b] of cut) out = out.flatMap(([x, y]): Seg[] => (b <= x || a >= y ? [[x, y]] : [...(a > x ? [[x, a] as Seg] : []), ...(b < y ? [[b, y] as Seg] : [])]));
  return out;
}
/** Các nét phải vẽ: bỏ chỗ đã có viền thật, hai nét gần như trùng nhau (lệch tối đa tol) chỉ giữ một */
export function settle(lines: Lines, tol: number): [number, Seg[]][] {
  const out: [number, Seg[]][] = [];
  for (const at of [...lines.keys()].sort((a, b) => a - b)) {
    if (!lines.get(at)!.grid.length) continue;
    const cut: Seg[] = [];
    for (let k = at - tol; k <= at + tol; k++) cut.push(...(lines.get(k)?.solid ?? []));
    for (let i = out.length - 1; i >= 0 && out[i][0] >= at - tol; i--) cut.push(...out[i][1]);
    const s = minus(union(lines.get(at)!.grid), union(cut)).filter(([a, b]) => b - a > tol);
    if (s.length) out.push([at, s]);
  }
  return out;
}
/** Phần của khung ô không bị các mặt nạ chỗ sang trang che */
function pieces(q: Box, masks: Box[]): Box[] {
  let out = [q];
  for (const m of masks) if (m.l < q.r - 2 && m.r > q.l + 2) out = out.flatMap((x) => (m.b <= x.t || m.t >= x.b ? [x] : [...(m.t > x.t + 1 ? [{ ...x, b: m.t }] : []), ...(m.b < x.b - 1 ? [{ ...x, t: m.b }] : [])]));
  return out;
}
const boxOf = (e: Element): Box => { const q = e.getBoundingClientRect(); return { l: q.left, t: q.top, r: q.right, b: q.bottom }; };

/** Gắn lớp vẽ vào vùng cuộn. near: các khối cấp cao quanh khoảng đang xem. Trả về hàm vẽ lại (gọi sau mỗi lần dàn trang) và hàm gỡ */
export function gridLayer(host: HTMLElement, near: (root: HTMLElement, y0: number, y1: number) => ArrayLike<Element>) {
  const NS = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(NS, 'svg');
  svg.setAttribute('class', 'grid-lines'); svg.setAttribute('aria-hidden', 'true'); svg.setAttribute('shape-rendering', 'crispEdges');
  svg.innerHTML = '<g><path fill="none" stroke="#000" stroke-width="1" stroke-dasharray="1 1"/><g fill="none"></g></g>';
  const g = svg.querySelector('g')!, path = g.querySelector('path')!, dbl = g.querySelector('g')!;
  host.appendChild(svg);
  let raf = 0, prev = '', at = 0;
  const paint = () => {
    cancelAnimationFrame(raf); raf = 0;
    const doc = host.querySelector<HTMLElement>('.doc'), hb = host.getBoundingClientRect();
    if (!doc || !hb.height) return;
    // k: số điểm ảnh màn hình của một nét (điện thoại 3 điểm ảnh/px: 2, không thì mảnh tới mức không thấy)
    const dpr = window.devicePixelRatio || 1, k = Math.max(1, Math.round(dpr / 2.01)), u = dpr / k;
    const pad = hb.height * 0.6, y0 = hb.top - pad, y1 = hb.bottom + pad; at = host.scrollTop;
    const H: Lines = new Map(), V: Lines = new Map(), n = (v: number) => Math.round(v * u);
    const put = (m: Lines, pos: number, a: number, b: number, solid: boolean) => { const p = n(pos), l = m.get(p) ?? m.set(p, { grid: [], solid: [] }).get(p)!; if (b > a) l[solid ? 'solid' : 'grid'].push([n(a), n(b)]); };
    /* Viền đôi mảnh (0,25–0,5 pt): cả hai nét và khe chưa đủ 3 điểm ảnh nên trình duyệt tô đặc thành một nét. Kẻ chồng lên một nét 3 điểm màu viền rồi
       một nét 1 điểm màu nền ở giữa → thấy rõ hai nét như Word, không làm hàng cao thêm, không đổi độ dày ghi trong tệp */
    const twin: { v: boolean; at: number; a: number; b: number; ink: string; bg: string }[] = [], wide = { H: new Map<number, Seg[]>(), V: new Map<number, Seg[]>() };
    const grid = doc.classList.contains('tbl-lines') && !host.classList.contains('pp-mode');
    const table = (t: HTMLTableElement, masks: Box[], clip: Box | null) => {
      if (t.classList.contains('po-drag') || t.closest('[style*="rotate"]')) return;
      const lo = clip ? Math.max(y0, clip.t) : y0, hi = clip ? Math.min(y1, clip.b) : y1;
      const tq = t.getBoundingClientRect(); if (!tq.height || tq.bottom < lo || tq.top > hi) return;
      const z = (tq.width / (t.offsetWidth || 1) || 1) * dpr, col = getComputedStyle(t).borderCollapse === 'collapse';
      const edge = (v: boolean, pos: number, a: number, b: number, st: string, w: string, ink: string, bg: string) => {
        const p = n(pos), px = parseFloat(w);
        if (st === 'double') { if (col && Math.floor(px * z + 0.01) < 3 * k) twin.push({ v, at: p, a: n(a), b: n(b), ink, bg: /^(transparent|rgba\(.*, 0\))$/.test(bg) ? '#fff' : bg }); }
        else if (px > 2) { const m = v ? wide.V : wide.H; (m.get(p) ?? m.set(p, []).get(p)!).push([n(a), n(b)]); }
      };
      for (const row of Array.from(t.rows)) {
        if (row.classList.contains('pg-gap')) continue;
        const q = row.getBoundingClientRect(); if (!q.height || q.top > hi) continue;
        const off = q.bottom < lo;
        for (const c of Array.from(row.cells)) {
          if (off && c.rowSpan < 2) continue;
          let cs: CSSStyleDeclaration | null = null;
          for (const r of Array.from(c.getClientRects())) {
            if (r.bottom < lo || r.top > hi || !r.width) continue;
            cs ??= getComputedStyle(c);
            const none = (st: string, w: string) => st === 'none' || st === 'hidden' || !parseFloat(w);
            const sT = !none(cs.borderTopStyle, cs.borderTopWidth), sR = !none(cs.borderRightStyle, cs.borderRightWidth), sB = !none(cs.borderBottomStyle, cs.borderBottomWidth), sL = !none(cs.borderLeftStyle, cs.borderLeftWidth);
            for (const x of pieces({ l: r.left, t: r.top, r: r.right, b: r.bottom }, masks)) {
              const l = clip ? Math.max(x.l, clip.l) : x.l, e = clip ? Math.min(x.r, clip.r) : x.r, a = clip ? Math.max(x.t, clip.t) : x.t, b = clip ? Math.min(x.b, clip.b) : x.b;
              if (e <= l || b <= a) continue;
              if (grid) {
                if (a === x.t) put(H, a, l, e, sT); if (b === x.b) put(H, b, l, e, sB);
                if (l === x.l) put(V, l, a, b, sL); if (e === x.r) put(V, e, a, b, sR);
              }
              const bg = cs.backgroundColor;
              if (sT && a === x.t) edge(false, a, l, e, cs.borderTopStyle, cs.borderTopWidth, cs.borderTopColor, bg); if (sB && b === x.b) edge(false, b, l, e, cs.borderBottomStyle, cs.borderBottomWidth, cs.borderBottomColor, bg);
              if (sL && l === x.l) edge(true, l, a, b, cs.borderLeftStyle, cs.borderLeftWidth, cs.borderLeftColor, bg); if (sR && e === x.r) edge(true, e, a, b, cs.borderRightStyle, cs.borderRightWidth, cs.borderRightColor, bg);
            }
          }
        }
      }
    };
    {
      for (const ed of Array.from(host.querySelectorAll<HTMLElement>('.ed'))) {
        if (ed.closest('.mp-wrap.mirrored')) continue; // tài liệu thật đang ẩn sau lưới bản sao (bản Mac)
        const cell = ed.closest('.mp-cell'), clip = cell && boxOf(cell);
        if (clip && (clip.b < y0 || clip.t > y1)) continue;
        const ovl = ed.classList.contains('pg-ovl');
        const masks = ovl ? [] : Array.from(ed.parentElement?.querySelectorAll(':scope > .pg-ovl > *') ?? [], boxOf).filter((m) => m.b > y0 && m.t < y1);
        for (const b of ovl || cell ? [ed] : Array.from(near(ed, y0, y1))) { if (b.tagName === 'TABLE') table(b as HTMLTableElement, masks, clip); b.querySelectorAll('table').forEach((t) => table(t, masks, clip)); }
      }
    }
    const tol = Math.max(1, Math.round(1.2 * u)), hs = settle(H, tol);
    // vạch ranh giới đoạn, khung vùng soạn thảo: trùng cạnh bảng thì cạnh bảng giữ nguyên, phần còn lại mới kẻ thêm
    for (const [y, l] of hs) H.get(y)!.solid.push(...l);
    H.forEach((l) => { l.grid = []; });
    host.querySelectorAll('.bnd-ovl > i, .bounds').forEach((i) => {
      if (i.closest('.mp-wrap.mirrored')) return;
      const cell = i.closest('.mp-cell'), clip = cell && boxOf(cell), box = i.classList.contains('bounds');
      for (const r of Array.from(i.getClientRects())) {
        if (r.bottom < y0 || r.top > y1 || (clip && (r.top < clip.t - 1 || r.bottom > clip.b + 1)) || !r.width) continue;
        put(H, r.top, r.left, r.right, false);
        if (box) { put(H, r.bottom, r.left, r.right, false); put(V, r.left, r.top, r.bottom, false); put(V, r.right, r.top, r.bottom, false); }
      }
    });
    hs.push(...settle(H, tol));
    // lớp vạch nằm trên chữ và màu nền đoạn: chừa chỗ hình nổi (ảnh, hộp chữ) để vạch không gạch ngang hình; hình nằm sau chữ thì vạch vẫn đi qua
    const pics: Box[] = [];
    if (hs.length) for (const e of Array.from(host.querySelectorAll<HTMLElement>('.ed :is(img, .shape, .textbox, .chart)'))) {
      if (e.closest('[data-wrap="behind"]') || e.closest('.mp-wrap.mirrored') || e.parentElement?.closest('.shape')) continue;
      const q = e.getBoundingClientRect(); if (!q.height || !q.width || q.bottom < y0 || q.top > y1) continue;
      const solid = e.tagName === 'IMG' || !!e.querySelector('image, path[fill^="#"], path[fill^="url"], rect[fill^="#"]') || !/^(transparent|rgba\(.*, 0\))$/.test(getComputedStyle(e).backgroundColor);
      if (solid) pics.push({ l: n(q.left), t: n(q.top), r: n(q.right), b: n(q.bottom) });
    }
    const clear = (s: Seg[], v: boolean, at: number) => { const cut = pics.filter((q) => (v ? at > q.l && at < q.r : at > q.t && at < q.b)).map((q): Seg => (v ? [q.t, q.b] : [q.l, q.r])); return cut.length ? minus(s, union(cut)) : s; };
    const ox = n(hb.left), oy = n(hb.top); let d = '';
    // tọa độ theo góc vùng cuộn, tính bằng điểm ảnh màn hình; cộng chỗ cuộn hiện tại
    const sx = host.scrollLeft, sy = host.scrollTop, px = Math.round(sx * u), py = Math.round(sy * u);
    // nét đứt một chấm, một hở; bắt đầu ở tọa độ chẵn để các đoạn nối nhau không lệch nhịp
    const ev = (v: number) => v + (v & 1);
    for (const [y, l] of hs) for (const [a, b] of clear(l, false, y)) d += `M${ev(a - ox + px)} ${y - oy + py + 0.5}H${b - ox + px + 1}`;
    for (const [x, l] of settle(V, tol)) for (const [a, b] of clear(l, true, x)) d += `M${x - ox + px + 0.5} ${ev(a - oy + py)}V${b - oy + py + 1}`;
    const ink = new Map<string, string>(), gap = new Map<string, string>(), add = (m: Map<string, string>, c: string, p: string) => m.set(c, (m.get(c) ?? '') + p);
    for (const w of twin) for (const [a, b] of minus([[w.a, w.b]], union((w.v ? wide.V : wide.H).get(w.at) ?? []))) { // cạnh có nét liền dày hơn của ô bên cạnh thì nét đó thắng
      const c = w.v ? w.at - ox + px + 0.5 : w.at - oy + py + 0.5, o = w.v ? py - oy : px - ox;
      add(ink, w.ink, w.v ? `M${c} ${a + o - 1}V${b + o + 2}` : `M${a + o - 1} ${c}H${b + o + 2}`); add(gap, w.bg, w.v ? `M${c} ${a + o}V${b + o + 1}` : `M${a + o} ${c}H${b + o + 1}`);
    }
    const tw = [...ink].map(([c, p]) => `<path stroke="${c}" stroke-width="3" d="${p}"/>`).join('') + [...gap].map(([c, p]) => `<path stroke="${c}" stroke-width="1" d="${p}"/>`).join('');
    const left = (ox - px) / u - hb.left + sx - host.clientLeft, top = (oy - py) / u - hb.top + sy - host.clientTop;
    const now = (d || tw) && `${left.toFixed(3)}|${top.toFixed(3)}|${u}|${d}${tw}`;
    if (now === prev) return;
    prev = now;
    svg.style.left = left + 'px'; svg.style.top = top + 'px';
    g.setAttribute('transform', `scale(${1 / u})`); path.setAttribute('d', d); dbl.innerHTML = tw;
  };
  const ask = () => { if (!raf) raf = requestAnimationFrame(paint); };
  const onScroll = () => { if (Math.abs(host.scrollTop - at) > host.clientHeight * 0.3) ask(); };
  let live = 0;
  const onLive = () => { live = performance.now(); paint(); }; // table-fold.ts báo ngay sau khi đổi cột, hàng: vẽ cùng khung hình, không trễ một nhịp
  const onMove = (e: PointerEvent) => { if (e.buttons && prev && performance.now() - live > 200) ask(); }; // đang kéo cột, hàng, cạnh bảng
  // đổi cỡ cửa sổ, tài liệu cao thêm: vẽ ngay trong khung hình đó
  // (cả .doc: cửa sổ hẹp, rộng lại thì trang dời ngang mà vùng chữ không đổi cỡ)
  const ro = new ResizeObserver(paint); ro.observe(host); host.querySelectorAll('.doc').forEach((e) => ro.observe(e)); host.querySelectorAll('.ed').forEach((e) => ro.observe(e));
  host.addEventListener('scroll', onScroll, { passive: true }); host.addEventListener('input', ask); host.addEventListener('po-live', onLive); document.addEventListener('pointermove', onMove, { passive: true });
  return { ask, stop: () => { cancelAnimationFrame(raf); ro.disconnect(); host.removeEventListener('scroll', onScroll); host.removeEventListener('input', ask); host.removeEventListener('po-live', onLive); document.removeEventListener('pointermove', onMove); svg.remove(); } };
}
