/* Bản sao từng trang của Writer (trang in, bản xem trước khi in, lưới nhiều trang trên WebKit): mỗi bản chỉ mang phần tài liệu nằm trên trang đó.
   Trước 27/12/2026 mỗi trang là một bản sao cả thân tài liệu dịch lên → tài liệu N trang thành N lần N trang, mở bảng In là treo, cuộn thì giật.
   Cách làm: đo vị trí từng khối trên bản đủ; trang k giữ các khối, hàng bảng chạm vào trang và một khối đệm mỗi đầu, phần bị bỏ thay bằng khoảng trống đúng chiều cao và mang theo số đếm CSS (số đề mục, cột TT).
   Trang cắt xong được đo lại so với bản đủ; lệch thì nơi gọi dùng bản đủ cho trang đó nên bố cục không bao giờ khác tài liệu đang thấy. */

export interface PageBox { x: number; y: number; w: number; h: number }
/** Mảng tính từng phần tử khi cần, nhớ kết quả */
export function lazyPages(n: number, get: (i: number) => string): string[] {
  const out: string[] = new Array(n);
  for (let i = 0; i < n; i++) {
    Object.defineProperty(out, i, {
      configurable: true, enumerable: true,
      get() { const v = get(i); Object.defineProperty(out, i, { configurable: true, enumerable: true, writable: true, value: v }); return v; },
    });
  }
  return out;
}

type Op = ['reset' | 'inc' | 'set', string, number];
type Span = [top: number, bottom: number];
/** gốc tọa độ (px màn hình) và tỉ lệ hiển thị của bản được đo */
interface Measure { x: number; y: number; z: number }
interface Box { t: number; b: number; l: number; w: number }
const boxOf = (e: Element, m: Measure): Box => { const r = e.getBoundingClientRect(); return { t: (r.top - m.y) / m.z, b: (r.bottom - m.y) / m.z, l: (r.left - m.x) / m.z, w: r.width / m.z }; };
const EPS = 0.35, EPSY = 0.55; // dung sai so với bản đủ (px): ngang, dọc
const parseCounter = (kind: Op[0], v: string): Op[] => {
  if (!v || v === 'none') return [];
  const out: Op[] = []; const re = /(\S+)\s+(-?\d+)/g; let m;
  while ((m = re.exec(v))) out.push([kind, m[1], +m[2]]);
  return out;
};
/** tác động của một phần tử (kể cả bên trong) lên số đếm của các phần tử đứng sau nó; số đếm đặt lại bên trong chỉ có hiệu lực bên trong */
function counterOps(el: Element): Op[] {
  const c = getComputedStyle(el);
  const out = [...parseCounter('reset', c.counterReset), ...parseCounter('inc', c.counterIncrement), ...parseCounter('set', c.counterSet)];
  const local = new Set<string>();
  for (const k of Array.from(el.children)) for (const op of counterOps(k)) { if (op[0] === 'reset') local.add(op[1]); if (!local.has(op[1])) out.push(op); }
  return out;
}
/** gộp nhiều tác động thành thuộc tính CSS của một phần tử thay thế */
function counterCss(ops: Op[][]): string {
  const abs = new Map<string, number>(), inc = new Map<string, number>();
  for (const l of ops) for (const [k, c, v] of l) { if (k !== 'inc') { abs.set(c, v); inc.delete(c); } else if (abs.has(c)) abs.set(c, abs.get(c)! + v); else inc.set(c, (inc.get(c) ?? 0) + v); }
  const j = (m: Map<string, number>) => Array.from(m).map(([c, v]) => `${c} ${v}`).join(' ');
  return (abs.size ? `counter-reset:${j(abs)};` : '') + (inc.size ? `counter-increment:${j(inc)};` : '');
}

/** khoảng dọc của một khối, tính cả hình neo hay nội dung thò ra ngoài khối */
function spanOf(el: Element, m: Measure): Span {
  let a = Infinity, b = -Infinity;
  const add = (e: Element) => { const r = e.getBoundingClientRect(); if (r.width || r.height) { a = Math.min(a, (r.top - m.y) / m.z); b = Math.max(b, (r.bottom - m.y) / m.z); } };
  add(el); el.querySelectorAll('*').forEach(add);
  return [a, b];
}
const inFlow = (el: Element) => { const c = getComputedStyle(el); return c.position !== 'absolute' && c.position !== 'fixed' && c.float === 'none' && c.display !== 'none'; };
/** các khối chạm vào [y0, y1], thêm một khối đệm mỗi đầu */
function range(sp: Span[], y0: number, y1: number): [number, number] | null {
  let f = -1, l = -1;
  sp.forEach(([a, b], i) => { if (b > y0 && a < y1) { if (f < 0) f = i; l = i; } });
  return f < 0 ? null : [Math.max(0, f - 1), Math.min(sp.length - 1, l + 1)];
}

interface TableInfo { rows: HTMLTableRowElement[]; spans: Span[]; ops: Op[][]; cols: number[]; fixed: boolean; edge: string }
/** bảng dài hơn một trang rưỡi: cắt theo hàng. Bề rộng cột ghi sẵn để không phụ thuộc các hàng bị bỏ */
function tableInfo(t: HTMLTableElement, m: Measure, pageH: number): TableInfo | null {
  const rows = Array.from(t.rows), box = t.getBoundingClientRect();
  if (rows.length < 4 || box.height / m.z < pageH * 1.5) return null;
  const edges = new Map<number, number>();
  const busy: number[] = []; // số hàng còn bị ô gộp dọc chiếm ở từng cột
  let n = 0;
  for (const r of rows) {
    let c = 0;
    for (const td of Array.from(r.cells)) {
      while (busy[c] > 0) c++;
      const b = td.getBoundingClientRect();
      if (b.width) { if (!edges.has(c)) edges.set(c, b.left - box.left); if (!edges.has(c + td.colSpan)) edges.set(c + td.colSpan, b.right - box.left); }
      for (let i = 0; i < td.colSpan; i++) busy[c + i] = td.rowSpan;
      c += td.colSpan; n = Math.max(n, c);
    }
    for (let i = 0; i < busy.length; i++) if (busy[i] > 0) busy[i]--;
  }
  const cols: number[] = [];
  for (let i = 0; i < n; i++) { const a = edges.get(i), b = edges.get(i + 1); if (a === undefined || b === undefined) { cols.length = 0; break; } cols.push((b - a) / m.z); }
  const own = Array.from(t.querySelectorAll<HTMLElement>(':scope > colgroup > col, :scope > col'));
  const fixed = getComputedStyle(t).tableLayout === 'fixed' && own.length > 0 && own.every((x) => x.style.width || x.getAttribute('width'));
  if (!fixed && !cols.length) return null;
  const first = rows[0].cells, e0 = first.length ? getComputedStyle(first[0]) : null, e1 = first.length ? getComputedStyle(first[first.length - 1]) : null;
  const edge = e0 && e1 ? `border-left:${e0.borderLeftWidth} ${e0.borderLeftStyle} ${e0.borderLeftColor};border-right:${e1.borderRightWidth} ${e1.borderRightStyle} ${e1.borderRightColor};` : '';
  return { rows, spans: rows.map((r) => spanOf(r, m)), ops: rows.map(counterOps), cols, fixed: fixed && !cols.length, edge };
}
/** nới vùng hàng để không cắt ngang ô gộp dọc */
function closeSpans(t: TableInfo, [f, l]: [number, number]): [number, number] {
  for (let again = true; again; ) {
    again = false;
    t.rows.forEach((r, i) => {
      const e = i + Math.max(1, ...Array.from(r.cells).map((c) => c.rowSpan)) - 1;
      if (i < f && e >= f) { f = i; again = true; }
      if (i >= f && i <= l && e > l) { l = Math.min(e, t.rows.length - 1); again = true; }
    });
  }
  return [f, l];
}

export interface Cut {
  el: HTMLElement;
  /** gọi khi `el` đã nằm trong trang: chỉnh khoảng trống cho khối đầu đúng chỗ rồi so với bản đủ. false = lệch, phải dùng bản đủ. z: tỉ lệ đang hiển thị */
  settle: (z?: number) => boolean;
  /** khối, hàng bảng gốc → bản chép (chỉ những phần được chép nguyên) */
  map: Map<Node, Node>;
}
/** Tỉ lệ đang hiển thị của `sec`. Chia cho bề rộng ghi trong style chứ không dùng offsetWidth: offsetWidth làm tròn (1122,67 → 1123),
    ở trang thứ 100 vị trí tính ra lệch hơn 30 px */
export const scaleOf = (sec: HTMLElement) => sec.getBoundingClientRect().width / (parseFloat(sec.style.width) || sec.offsetWidth || 1) || 1;
/** Đo bản đủ `sec` (`.body-sec`, đang nằm trong trang, hiển thị ở tỉ lệ z) → hàm cắt trang k. null: tài liệu không cắt được theo khối */
export function pageCutter(sec: HTMLElement, boxes: PageBox[], z = 1): ((k: number) => Cut) | null {
  const ed = sec.querySelector<HTMLElement>(':scope > .body-flow > .body-ed'), flow = ed?.parentElement;
  if (!ed || !flow || boxes.length < 3) return null;
  // chữ nằm trực tiếp trong vùng soạn thảo (không thuộc khối nào)
  if (Array.from(ed.childNodes).some((x) => x.nodeType === 3 && x.nodeValue!.trim())) return null;
  const org = sec.getBoundingClientRect(), pageH = Math.min(...boxes.map((b) => b.h));
  const edCs = getComputedStyle(ed), edTop = (ed.getBoundingClientRect().top - org.top) / z + parseFloat(edCs.borderTopWidth) + parseFloat(edCs.paddingTop);
  const m: Measure = { x: org.left, y: org.top, z };
  const kids = Array.from(ed.children) as HTMLElement[], spans = kids.map((e) => spanOf(e, m)), ops = kids.map(counterOps), flowing = kids.map(inFlow);
  const tables = new Map<number, TableInfo>();
  kids.forEach((e, i) => { if (e.tagName === 'TABLE') { const t = tableInfo(e as HTMLTableElement, m, pageH); if (t) tables.set(i, t); } });
  const pos = new Map<Element, Box>();
  const keepPos = (e: Element) => pos.set(e, boxOf(e, m));
  kids.forEach(keepPos); tables.forEach((t) => t.rows.forEach((r) => { keepPos(r); Array.from(r.cells).forEach(keepPos); }));
  // lớp nền, đầu/chân trang, lớp phủ: phần tử đặt tuyệt đối thì chỉ giữ cái chạm vào trang
  type Layer = { e: Element; abs: boolean; none: boolean; span: Span; parts?: Layer[] };
  const layerOf = (e: Element, deep: boolean): Layer => {
    const c = getComputedStyle(e);
    return { e, abs: c.position === 'absolute', none: c.display === 'none', span: spanOf(e, m), parts: deep && e.children.length > 1 && e instanceof HTMLElement && !e.matches('.sheet, .sheet-ov') ? Array.from(e.children).map((x) => layerOf(x, false)) : undefined };
  };
  const layers = new Map([...Array.from(sec.children), ...Array.from(flow.children)].filter((e) => e !== flow && e !== ed).map((e) => [e, layerOf(e, true)] as const));

  return (k) => {
    const b = boxes[k], a0 = b.y - 1, a1 = b.y + b.h + 1;
    const hit = (s: Span) => s[1] > a0 && s[0] < a1;
    const pairs: [Element, Element][] = [], map = new Map<Node, Node>();
    const fix: { gap: HTMLElement; of: Element; at: Element }[] = [];
    const ends: { gap: HTMLElement; of: Element; at: Element }[] = []; // khoảng trống cuối bảng bị cắt: bù cho bảng cao đúng bằng bản đủ
    const cutTable = (i: number): HTMLElement => {
      const src = kids[i] as HTMLTableElement, t = tables.get(i)!, r0 = range(t.spans, a0, a1);
      if (!r0) return src.cloneNode(true) as HTMLElement;
      const [f, l] = closeSpans(t, r0);
      if (f === 0 && l === t.rows.length - 1) return src.cloneNode(true) as HTMLElement;
      const out = src.cloneNode(false) as HTMLTableElement;
      const ncol = Math.max(t.cols.length, 1);
      if (!t.fixed) {
        out.style.tableLayout = 'fixed'; out.style.boxSizing = 'border-box'; out.style.width = pos.get(src)!.w + 'px';
        const cg = document.createElement('colgroup'); t.cols.forEach((w) => { const c = document.createElement('col'); c.style.width = w + 'px'; cg.appendChild(c); }); out.appendChild(cg);
      }
      const gapRow = (from: number, to: number) => {
        const tr = document.createElement('tr'); tr.dataset.pogap = ''; const h = pos.get(t.rows[to])!.b - pos.get(t.rows[from])!.t;
        tr.style.cssText = `height:${h}px;${counterCss(t.ops.slice(from, to + 1))}`;
        // viền gộp: bề rộng bảng tính theo viền hai mép của hàng đầu nên hàng thay thế giữ hai viền đó
        tr.innerHTML = `<td colspan="${ncol}" style="padding:0;border:0;${t.edge}height:${h}px"></td>`;
        return tr;
      };
      const secs = new Map<Element, Element>();
      for (const c of Array.from(src.children)) {
        if (/^(THEAD|TBODY|TFOOT)$/.test(c.tagName)) { const s = c.cloneNode(false) as Element; secs.set(c, s); out.appendChild(s); }
        else if (!/^COL(GROUP)?$/.test(c.tagName) || t.fixed) out.appendChild(c.cloneNode(true));
      }
      for (let r = f; r <= l; r++) {
        const row = t.rows[r], cl = row.cloneNode(true) as HTMLTableRowElement, to = secs.get(row.parentElement!) ?? out;
        if (r === f && f > 0) { const g = gapRow(0, f - 1); to.appendChild(g); fix.push({ gap: g, of: row, at: cl }); }
        to.appendChild(cl); pairs.push([row, cl]); map.set(row, cl);
        Array.from(row.cells).forEach((c, j) => pairs.push([c, cl.cells[j]]));
        if (r === l && l < t.rows.length - 1) { const g = gapRow(l + 1, t.rows.length - 1); to.appendChild(g); ends.push({ gap: g, of: src, at: out }); }
      }
      return out;
    };
    const cutEd = () => {
      const out = ed.cloneNode(false) as HTMLElement, r = range(spans, a0, a1); if (!r) return out;
      let f = r[0]; while (f > 0 && !flowing[f]) f--;
      let gap: HTMLElement | null = null;
      if (f > 0) {
        gap = document.createElement('div'); gap.className = 'po-gap';
        gap.style.cssText = `margin:0;padding:0;border:0;height:${Math.max(0, pos.get(kids[f])!.t - edTop)}px;${counterCss(ops.slice(0, f))}`;
        out.appendChild(gap);
      }
      for (let i = f; i <= r[1]; i++) {
        const c = tables.has(i) ? cutTable(i) : kids[i].cloneNode(true) as HTMLElement;
        if (i === f && gap) fix.unshift({ gap, of: kids[i], at: c });
        out.appendChild(c); pairs.push([kids[i], c]); if (c.childNodes.length === kids[i].childNodes.length && !c.querySelector(':scope > * > tr[data-pogap], :scope > tr[data-pogap]')) map.set(kids[i], c);
      }
      return out;
    };
    const addLayer = (l: Layer, into: Element) => {
      if (l.none) return;
      if (l.parts) { const o = l.e.cloneNode(false) as Element; l.parts.forEach((x) => { if (!x.none && (!x.abs || hit(x.span))) o.appendChild(x.e.cloneNode(true)); }); into.appendChild(o); return; }
      if (!l.abs || hit(l.span)) into.appendChild(l.e.cloneNode(true));
    };
    const el = sec.cloneNode(false) as HTMLElement;
    for (const c of Array.from(sec.children)) {
      if (c !== flow) { const l = layers.get(c); if (l) addLayer(l, el); continue; }
      const fl = flow.cloneNode(false) as HTMLElement;
      for (const x of Array.from(flow.children)) { if (x === ed) fl.appendChild(cutEd()); else { const l = layers.get(x); if (l) addLayer(l, fl); } }
      el.appendChild(fl);
    }
    const grow = (gap: HTMLElement, d: number) => {
      const h = parseFloat(gap.style.height) + d; if (h < 0) return false;
      gap.style.height = h + 'px'; const td = gap.firstElementChild as HTMLElement | null; if (td) td.style.height = h + 'px';
      return true;
    };
    const settle = (z2 = 1) => {
      const o = el.getBoundingClientRect(), m2: Measure = { x: o.left, y: o.top, z: z2 };
      for (const q of fix) {
        for (let t = 0; t < 2; t++) {
          const d = pos.get(q.of)!.t - boxOf(q.at, m2).t; if (Math.abs(d) < 0.01) break;
          if (!grow(q.gap, d)) break;
        }
      }
      for (const q of ends) { const d = pos.get(q.of)!.b - boxOf(q.at, m2).b; if (Math.abs(d) >= 0.01) grow(q.gap, d); }
      for (const [s, c] of pairs) {
        if (s.matches('.brk, .pg-gap')) continue; // chỉ là khoảng trống sang trang, không có gì để thấy
        const p = pos.get(s)!; if (p.b <= a0 || p.t >= a1 || (!p.w && p.b === p.t)) continue;
        const r = boxOf(c, m2); // hàng bảng: bề ngang so ở từng ô
        if (Math.abs(r.t - p.t) > EPSY || (s.tagName !== 'TR' && (Math.abs(r.l - p.l) > EPS || Math.abs(r.w - p.w) > EPS)) || Math.abs(r.b - r.t - p.b + p.t) > 1) { window.__poSliceFull = (window.__poSliceFull ?? 0) + 1; (window.__poSliceWhy ??= []).push(`trang ${k + 1} ${s.tagName}.${s.className} “${(s.textContent ?? '').slice(0, 30)}” lệch ${[r.t - p.t, r.l - p.l, r.w - p.w, r.b - r.t - p.b + p.t].map((v) => v.toFixed(2)).join(' ')}`); return false; }
      }
      return true;
    };
    return { el, settle, map };
  };
}

/** Các trang in: shell = lớp và kiểu của `.doc` in ra; body = `.body-sec` đang hiển thị. Nội dung từng trang chỉ dựng khi cần tới */
export function slicePages(shell: { cls: string; style: string }, body: HTMLElement, boxes: PageBox[], clean: (h: string) => string): string[] {
  const wrapHtml = (b: { x: number; y: number }, inner: string) => `<div class="${shell.cls}" style="${shell.style.replace(/&/g, '&amp;').replace(/"/g, '&quot;')}"><div class="po-shift" style="transform:translate(${-b.x}px, ${-b.y}px)">${inner}</div></div>`;
  const bodyHtml = clean(body.outerHTML), full = (k: number) => wrapHtml(boxes[k], bodyHtml);
  if (boxes.length < 3) return lazyPages(boxes.length, full);
  // bản đủ dựng ngoài màn hình đúng cách hiển thị khi in (khác màn hình: lưới nhiều trang, thu phóng, khung ranh giới)
  const stage = document.createElement('div');
  stage.className = 'po-print'; stage.setAttribute('aria-hidden', 'true');
  stage.style.cssText = 'position:fixed;left:-30000px;top:0;visibility:hidden;pointer-events:none;width:400mm';
  stage.innerHTML = `<div class="po-page" style="position:relative;overflow:hidden;width:${Math.max(...boxes.map((b) => b.w))}px;height:${boxes[0].h}px">${wrapHtml({ x: 0, y: 0 }, bodyHtml)}</div>`;
  const shift = stage.querySelector<HTMLElement>('.po-shift')!, sec = shift.firstElementChild as HTMLElement;
  // ảnh chưa nạp xong trong bản sao: lấy cỡ đang hiển thị
  const imgs = body.querySelectorAll('img');
  sec.querySelectorAll('img').forEach((im, i) => { const o = imgs[i]; if (o && !(im.style.height && im.style.width) && o.offsetWidth && o.offsetHeight) { im.style.width = o.offsetWidth + 'px'; im.style.height = o.offsetHeight + 'px'; } });
  document.body.appendChild(stage);
  let cut: ReturnType<typeof pageCutter>;
  try { cut = pageCutter(sec, boxes); } finally { stage.remove(); }
  if (!cut) return lazyPages(boxes.length, full);
  shift.replaceChildren(); // khung rỗng để đo từng trang
  return lazyPages(boxes.length, (k) => {
    const c = cut!(k);
    shift.replaceChildren(c.el); document.body.appendChild(stage);
    try { return c.settle() ? wrapHtml(boxes[k], clean(c.el.outerHTML)) : full(k); } finally { stage.remove(); shift.replaceChildren(); }
  });
}
declare global { interface Window { /** số trang phải dùng bản sao đủ, lý do (kiểm thử) */ __poSliceFull?: number; __poSliceWhy?: string[] } }
