import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { Eye, EyeOff, ChevronUp, ChevronDown, X } from 'lucide-react';
import { Dialog, VisualSelect } from '../../shell/ui';
import { wrapIcon } from '../../shell/menu-icons';

/* Đối tượng trong văn bản (ảnh, hình, biểu đồ, sơ đồ, hộp văn bản, nhóm) và các lệnh Sắp xếp như Word:
   Vị trí, Ngắt chữ, Đưa lên/xuống lớp, Ngăn Lựa chọn, Căn chỉnh, Nhóm, Xoay/Lật, Kích thước. */
export const OBJ_SEL = '.shape, .chart, img, .textbox, .obj-group';
export type Wrap = 'inline' | 'square' | 'tight' | 'through' | 'topBottom' | 'behind' | 'front';
export const WRAPS: { id: Wrap; label: string }[] = [
  { id: 'inline', label: 'Ảnh cùng dòng với chữ' },
  { id: 'square', label: 'Chữ bao quanh ảnh (hình vuông)' },
  { id: 'tight', label: 'Chữ bao khít theo ảnh' },
  { id: 'through', label: 'Chữ xuyên qua ảnh' },
  { id: 'topBottom', label: 'Chữ ở trên và dưới ảnh' },
  { id: 'behind', label: 'Ảnh nằm sau chữ' },
  { id: 'front', label: 'Ảnh nằm trước chữ (che chữ)' },
];
export const POSITIONS = ['Trên – trái', 'Trên – giữa', 'Trên – phải', 'Giữa – trái', 'Chính giữa', 'Giữa – phải', 'Dưới – trái', 'Dưới – giữa', 'Dưới – phải'];
export type Geo = {
  pitch: number; H: number; ml: number; mr: number; mt: number; mb: number; zoom: number;
  /** tài liệu nhiều khổ (W29): trang chứa y (tọa độ vùng chữ) và vùng chữ của trang k (x, y, W, H theo tọa độ vùng chữ, lề trang) */
  at?: (y: number) => number; pg?: (k: number) => { x: number; y: number; W: number; H: number; ml: number; mr: number; mt: number; mb: number };
};
/** vùng chữ của trang k theo tọa độ vùng chữ */
const areaOf = (g: Geo, k: number, W: number) => g.pg?.(k) ?? { x: 0, y: k * g.pitch, W, H: g.H, ml: g.ml, mr: g.mr, mt: g.mt, mb: g.mb };
const pageAt = (g: Geo, y: number) => Math.max(0, g.at ? g.at(y) : Math.floor(y / g.pitch));

export const objOf = (t: EventTarget | null): HTMLElement | null => {
  const el = (t as Element | null)?.closest?.(OBJ_SEL) as HTMLElement | null;
  if (!el || !el.closest('.ed')) return null;
  const grp = el.parentElement?.closest('.obj-group') as HTMLElement | null; // chọn cả nhóm
  return grp ?? el;
};
export const wrapOf = (el: HTMLElement): Wrap => (el.dataset.wrap as Wrap) || 'inline';
export const isFloating = (el: HTMLElement) => ['behind', 'front'].includes(wrapOf(el)) || el.classList.contains('obj-group');
const edOf = (el: HTMLElement) => el.closest('.ed') as HTMLElement;

export function objName(el: HTMLElement, i: number) {
  if (el.dataset.name) return el.dataset.name;
  const wk = el.classList.contains('wsh') ? (() => { try { const w = JSON.parse(el.dataset.ws ?? ''); return w.k === 'grp' ? 'Nhóm' : el.querySelector(':scope > .wsh-tx') ? 'Hộp văn bản' : w.prst === 'line' || String(w.prst ?? '').includes('Connector') ? 'Đường thẳng' : 'Hình'; } catch { return 'Hình'; } })() : '';
  const kind = wk ? wk : el.classList.contains('chart') ? 'Biểu đồ' : el.classList.contains('diagram') ? 'Sơ đồ' : el.classList.contains('obj-group') ? 'Nhóm' : el.tagName === 'IMG' ? 'Ảnh' : el.classList.contains('textbox') ? 'Hộp văn bản' : el.classList.contains('icon') ? 'Biểu tượng' : 'Hình';
  return `${kind} ${i + 1}`;
}
export const listObjects = (ed: HTMLElement) => Array.from(ed.querySelectorAll<HTMLElement>(OBJ_SEL)).filter((e) => !e.parentElement?.closest('.obj-group'));

/** Hộp chữ nhật của đối tượng trong hệ tọa độ vùng chữ (.ed), đã bỏ thu phóng. */
export function boxOf(el: HTMLElement, z: number) {
  const ed = edOf(el);
  const a = el.getBoundingClientRect(), b = ed.getBoundingClientRect();
  return { x: (a.left - b.left) / z, y: (a.top - b.top) / z, w: a.width / z, h: a.height / z };
}

function applyTransform(el: HTMLElement) {
  const r = +(el.dataset.rot ?? 0), fh = el.dataset.fh === '1', fv = el.dataset.fv === '1';
  el.style.transform = r || fh || fv ? `rotate(${r}deg) scale(${fh ? -1 : 1}, ${fv ? -1 : 1})` : '';
}
export function rotate(el: HTMLElement, deg: number, absolute = false) {
  const r = ((absolute ? deg : +(el.dataset.rot ?? 0) + deg) % 360 + 360) % 360;
  el.dataset.rot = String(r);
  applyTransform(el);
}
export function flip(el: HTMLElement, axis: 'h' | 'v') {
  const k = axis === 'h' ? 'fh' : 'fv';
  el.dataset[k] = el.dataset[k] === '1' ? '0' : '1';
  applyTransform(el);
}

const floats = (ed: HTMLElement) => listObjects(ed).filter(isFloating);
const zOf = (el: HTMLElement) => +(el.dataset.z ?? 0);
function setZ(el: HTMLElement, z: number) {
  el.dataset.z = String(z);
  el.style.zIndex = String(wrapOf(el) === 'behind' ? -100 + z : 10 + z);
}

/** Đặt kiểu ngắt chữ; khi chuyển sang nổi (sau/trước văn bản) giữ nguyên vị trí đang thấy. */
export function setWrap(el: HTMLElement, w: Wrap, z: number) {
  const ed = edOf(el);
  const box = boxOf(el, z);
  const wasFloat = isFloating(el);
  const s = el.style;
  s.float = ''; s.margin = ''; s.display = ''; s.shapeOutside = ''; s.position = ''; s.left = ''; s.top = ''; s.zIndex = '';
  el.dataset.wrap = w;
  if (w === 'inline') { delete el.dataset.wrap; return; }
  if (w === 'square' || w === 'tight' || w === 'through') {
    s.float = el.dataset.side === 'right' ? 'right' : 'left';
    s.margin = w === 'square' ? '4px 14px 8px 0' : '2px 6px 4px 0';
    if (w !== 'square') s.shapeOutside = 'margin-box';
    s.display = 'block';
    return;
  }
  if (w === 'topBottom') { s.display = 'block'; s.margin = '8px auto'; s.width = s.width || 'fit-content'; return; }
  // nổi: tọa độ tuyệt đối trong vùng chữ; neo vào đoạn chứa đối tượng như Word (placeShapes quy vị trí đang thấy ra lệch so với cột/đoạn)
  if (!el.dataset.anc) el.dataset.anc = JSON.stringify({ hr: 'column', x: 0, vr: 'paragraph', y: 0, wrap: 'none', z: 0, cell: 1 });
  delete el.dataset.pl;
  s.position = 'absolute';
  s.left = (wasFloat ? parseFloat(s.left) || box.x : box.x) + 'px';
  s.top = (wasFloat ? parseFloat(s.top) || box.y : box.y) + 'px';
  const maxZ = Math.max(0, ...floats(ed).filter((x) => x !== el).map(zOf));
  setZ(el, maxZ + 1);
}

export function ensureFloating(el: HTMLElement, z: number) {
  if (!isFloating(el)) setWrap(el, 'front', z);
}

/** Đặt nhanh vị trí theo lưới 3×3 trong vùng lề của trang đang chứa đối tượng. */
export function placeAt(el: HTMLElement, idx: number, g: Geo) {
  ensureFloating(el, g.zoom);
  const ed = edOf(el);
  const b = boxOf(el, g.zoom);
  const a = areaOf(g, pageAt(g, b.y + b.h / 2), ed.clientWidth);
  const col = idx % 3, row = Math.floor(idx / 3);
  el.style.left = a.x + [0, (a.W - b.w) / 2, a.W - b.w][col] + 'px';
  el.style.top = a.y + [0, (a.H - b.h) / 2, a.H - b.h][row] + 'px';
}

export function order(el: HTMLElement, op: 'front' | 'back' | 'fwd' | 'bwd' | 'aboveText' | 'belowText', z: number) {
  if (op === 'aboveText' || op === 'belowText') { setWrap(el, op === 'aboveText' ? 'front' : 'behind', z); return; }
  ensureFloating(el, z);
  const ed = edOf(el);
  const list = floats(ed).filter((x) => wrapOf(x) === wrapOf(el) || x.classList.contains('obj-group')).sort((a, b) => zOf(a) - zOf(b));
  const i = list.indexOf(el);
  list.splice(i, 1);
  const ni = op === 'front' ? list.length : op === 'back' ? 0 : op === 'fwd' ? Math.min(list.length, i + 1) : Math.max(0, i - 1);
  list.splice(ni, 0, el);
  list.forEach((x, j) => setZ(x, j + 1));
}

export type AlignRel = 'sel' | 'margin' | 'page';
export function align(els: HTMLElement[], how: 'l' | 'c' | 'r' | 't' | 'm' | 'b' | 'dh' | 'dv', rel: AlignRel, g: Geo) {
  if (!els.length) return;
  els.forEach((e) => ensureFloating(e, g.zoom));
  const ed = edOf(els[0]);
  const bx = els.map((e) => ({ e, ...boxOf(e, g.zoom) }));
  const a = areaOf(g, pageAt(g, bx[0].y), ed.clientWidth);
  let ref: { x: number; y: number; w: number; h: number };
  if (rel === 'sel' && els.length > 1) {
    const x0 = Math.min(...bx.map((b) => b.x)), y0 = Math.min(...bx.map((b) => b.y));
    ref = { x: x0, y: y0, w: Math.max(...bx.map((b) => b.x + b.w)) - x0, h: Math.max(...bx.map((b) => b.y + b.h)) - y0 };
  } else if (rel === 'page') ref = { x: a.x - a.ml, y: a.y - a.mt, w: a.W + a.ml + a.mr, h: a.H + a.mt + a.mb };
  else ref = { x: a.x, y: a.y, w: a.W, h: a.H };
  if (how === 'dh' || how === 'dv') {
    const hz = how === 'dh';
    const s = [...bx].sort((a, b) => (hz ? a.x - b.x : a.y - b.y));
    const total = s.reduce((a, b) => a + (hz ? b.w : b.h), 0);
    const span = hz ? ref.w : ref.h;
    const gap = s.length > 1 ? (span - total) / (s.length - 1) : 0;
    let pos = hz ? ref.x : ref.y;
    s.forEach((b) => { if (hz) b.e.style.left = pos + 'px'; else b.e.style.top = pos + 'px'; pos += (hz ? b.w : b.h) + gap; });
    return;
  }
  bx.forEach((b) => {
    if (how === 'l') b.e.style.left = ref.x + 'px';
    if (how === 'c') b.e.style.left = ref.x + (ref.w - b.w) / 2 + 'px';
    if (how === 'r') b.e.style.left = ref.x + ref.w - b.w + 'px';
    if (how === 't') b.e.style.top = ref.y + 'px';
    if (how === 'm') b.e.style.top = ref.y + (ref.h - b.h) / 2 + 'px';
    if (how === 'b') b.e.style.top = ref.y + ref.h - b.h + 'px';
  });
}

/** Gom các đối tượng nổi thành một nhóm; trả về phần tử nhóm. */
export function group(els: HTMLElement[], z: number): HTMLElement | null {
  if (els.length < 2) return null;
  els.forEach((e) => ensureFloating(e, z));
  const ed = edOf(els[0]);
  const bx = els.map((e) => ({ e, x: parseFloat(e.style.left) || 0, y: parseFloat(e.style.top) || 0, ...(() => { const b = boxOf(e, z); return { w: b.w, h: b.h }; })() }));
  const x0 = Math.min(...bx.map((b) => b.x)), y0 = Math.min(...bx.map((b) => b.y));
  const x1 = Math.max(...bx.map((b) => b.x + b.w)), y1 = Math.max(...bx.map((b) => b.y + b.h));
  const g = document.createElement('span');
  g.className = 'obj-group';
  g.contentEditable = 'false';
  g.dataset.wrap = 'front';
  Object.assign(g.style, { position: 'absolute', left: x0 + 'px', top: y0 + 'px', width: x1 - x0 + 'px', height: y1 - y0 + 'px' });
  (els[0].parentElement ?? ed).appendChild(g);
  bx.forEach((b) => { b.e.style.left = b.x - x0 + 'px'; b.e.style.top = b.y - y0 + 'px'; g.appendChild(b.e); });
  setZ(g, Math.max(...els.map(zOf)));
  return g;
}
export function ungroup(g: HTMLElement): HTMLElement[] {
  if (!g.classList.contains('obj-group')) return [g];
  const gx = parseFloat(g.style.left) || 0, gy = parseFloat(g.style.top) || 0;
  const kids = Array.from(g.children) as HTMLElement[];
  kids.forEach((k) => { k.style.left = (parseFloat(k.style.left) || 0) + gx + 'px'; k.style.top = (parseFloat(k.style.top) || 0) + gy + 'px'; g.before(k); });
  g.remove();
  return kids;
}

export function setSize(el: HTMLElement, w: number, h: number) {
  // đường thẳng nằm ngang/dọc (một chiều = 0) giữ nguyên chiều đó như Word
  const ws = el.classList.contains('wsh') ? (() => { try { return JSON.parse(el.dataset.ws ?? '') as { w: number; h: number; k: string }; } catch { return null; } })() : null;
  if (ws && ws.k === 'sp') {
    el.style.width = (ws.w < 1 ? 0 : Math.max(4, w)) + 'px';
    el.style.height = (ws.h < 1 ? 0 : Math.max(4, h)) + 'px';
    return; // SVG vẽ lại theo cỡ mới khi thả chuột (foldShape)
  }
  el.style.width = Math.max(12, w) + 'px';
  el.style.height = Math.max(12, h) + 'px';
  if (el.tagName === 'IMG') { el.style.maxWidth = 'none'; return; }
  const svg = el.querySelector(':scope > svg') as SVGSVGElement | null;
  if (svg) {
    if (!svg.getAttribute('viewBox')) svg.setAttribute('viewBox', `0 0 ${svg.getAttribute('width') ?? 100} ${svg.getAttribute('height') ?? 60}`);
    svg.style.width = '100%'; svg.style.height = '100%';
    if (!el.classList.contains('chart')) svg.setAttribute('preserveAspectRatio', 'none');
  }
}

/** Khung chọn, tay cầm đổi cỡ, tay cầm xoay; kéo để di chuyển đối tượng nổi. */
export function ObjTools(p: { host: HTMLElement | null; sel: HTMLElement[]; zoom: number; tick: number; onChange: () => void }) {
  const [boxes, setBoxes] = useState<{ el: HTMLElement; x: number; y: number; w: number; h: number; r: number }[]>([]);
  const drag = useRef<null | { kind: 'move' | 'size' | 'rot'; sx: number; sy: number; items: { el: HTMLElement; l: number; t: number; w: number; h: number }[]; cx: number; cy: number }>(null);
  const z = p.zoom / 100;
  const measure = () => {
    const host = p.host;
    if (!host) return setBoxes([]);
    const hr = host.getBoundingClientRect();
    setBoxes(p.sel.filter((e) => e.isConnected).map((e) => {
      const r0 = +(e.dataset.rot ?? 0);
      const t = e.style.transform; e.style.transform = '';
      const r = e.getBoundingClientRect();
      e.style.transform = t;
      // đường mảnh (cao/rộng ≈ 0): khung chọn tối thiểu 8px để bấm kéo được
      const pw = Math.max(0, 8 - r.width) / 2, ph = Math.max(0, 8 - r.height) / 2;
      return { el: e, x: r.left - hr.left + host.scrollLeft - pw, y: r.top - hr.top + host.scrollTop - ph, w: r.width + 2 * pw, h: r.height + 2 * ph, r: r0 };
    }));
  };
  useLayoutEffect(measure, [p.sel, p.tick, p.zoom, p.host]);
  useEffect(() => {
    const up = () => { if (drag.current) { drag.current = null; p.onChange(); } };
    const mv = (e: MouseEvent) => {
      const d = drag.current;
      if (!d) return;
      const dx = (e.clientX - d.sx) / z, dy = (e.clientY - d.sy) / z;
      d.items.forEach((it) => {
        if (d.kind === 'move') { it.el.style.left = it.l + dx + 'px'; it.el.style.top = it.t + dy + 'px'; }
        else if (d.kind === 'size') { const k = e.shiftKey ? 1 : 0; const nw = it.w + dx; setSize(it.el, nw, k ? (nw * it.h) / it.w : it.h + dy); }
        else { const a = (Math.atan2(e.clientY - d.cy, e.clientX - d.cx) * 180) / Math.PI + 90; rotate(it.el, e.shiftKey ? Math.round(a / 15) * 15 : Math.round(a), true); }
      });
      measure();
    };
    window.addEventListener('mousemove', mv);
    window.addEventListener('mouseup', up);
    return () => { window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); };
  });
  const start = (kind: 'move' | 'size' | 'rot', e: React.MouseEvent, target: HTMLElement) => {
    e.preventDefault(); e.stopPropagation();
    const els = kind === 'move' ? p.sel.filter((x) => x.isConnected) : [target];
    if (kind === 'move' && !els.every(isFloating)) return;
    const r = target.getBoundingClientRect();
    drag.current = { kind, sx: e.clientX, sy: e.clientY, cx: r.left + r.width / 2, cy: r.top + r.height / 2, items: els.map((el) => { const b = el.getBoundingClientRect(); return { el, l: parseFloat(el.style.left) || 0, t: parseFloat(el.style.top) || 0, w: b.width / z, h: b.height / z }; }) };
  };
  return (
    <div className="obj-layer">
      {boxes.map((b, i) => (
        <div key={i} className={'obj-box' + (isFloating(b.el) ? ' movable' : '') + (b.el.querySelector(':scope > .wsh-tx') ? ' txt' : '')} style={{ left: b.x, top: b.y, width: b.w, height: b.h, transform: b.r ? `rotate(${b.r}deg)` : undefined }} onMouseDown={(e) => start('move', e, b.el)}>
          {b.el.querySelector(':scope > .wsh-tx') && <><b className="obj-edge t" /><b className="obj-edge r" /><b className="obj-edge b" /><b className="obj-edge l" /></>}
          <i className="obj-rot" title="Kéo để xoay (giữ Shift: bước 15°)" onMouseDown={(e) => start('rot', e, b.el)} />
          <i className="obj-h br" title="Kéo để đổi cỡ (giữ Shift: giữ tỉ lệ)" onMouseDown={(e) => start('size', e, b.el)} />
          <i className="obj-h tl" /><i className="obj-h tr" /><i className="obj-h bl" />
        </div>
      ))}
    </div>
  );
}

/** Ngăn Lựa chọn: danh sách đối tượng, chọn nhanh, đổi tên, ẩn/hiện, đổi lớp. */
export function SelectionPane(p: { ed: HTMLElement | null; sel: HTMLElement[]; tick: number; zoom: number; onSelect: (els: HTMLElement[], add: boolean) => void; onChange: () => void; onClose: () => void }) {
  const [editing, setEditing] = useState<number | null>(null);
  const list = p.ed ? listObjects(p.ed) : [];
  const sorted = [...list].sort((a, b) => (isFloating(b) ? 1000 + zOf(b) : 0) - (isFloating(a) ? 1000 + zOf(a) : 0));
  const setHidden = (el: HTMLElement, h: boolean) => { el.style.visibility = h ? 'hidden' : ''; el.dataset.hidden = h ? '1' : ''; };
  return (
    <aside className="pane right sel-pane">
      <div className="pane-h">Lựa chọn <button className="icon-btn" onClick={p.onClose}><X size={14} /></button></div>
      <div className="sel-tools">
        <button className="btn sm" onClick={() => { list.forEach((e) => setHidden(e, false)); p.onChange(); }}>Hiện hết</button>
        <button className="btn sm" onClick={() => { list.forEach((e) => setHidden(e, true)); p.onChange(); }}>Ẩn hết</button>
        <span className="sp" />
        <button className="icon-btn" title="Đưa lên một lớp" disabled={p.sel.length !== 1} onClick={() => { order(p.sel[0], 'fwd', p.zoom / 100); p.onChange(); }}><ChevronUp size={14} /></button>
        <button className="icon-btn" title="Đưa xuống một lớp" disabled={p.sel.length !== 1} onClick={() => { order(p.sel[0], 'bwd', p.zoom / 100); p.onChange(); }}><ChevronDown size={14} /></button>
      </div>
      {!list.length && <div className="muted small">Chưa có đối tượng nào. Chèn ảnh, hình, biểu đồ hoặc sơ đồ từ tab Chèn.</div>}
      {sorted.map((el) => {
        const i = list.indexOf(el);
        const hidden = el.dataset.hidden === '1';
        return (
          <div key={i} className={'sel-item' + (p.sel.includes(el) ? ' on' : '') + (hidden ? ' off' : '')} onClick={(e) => p.onSelect([el], e.ctrlKey || e.metaKey || e.shiftKey)} onDoubleClick={() => setEditing(i)}>
            {editing === i
              ? <input autoFocus defaultValue={objName(el, i)} onBlur={(e) => { el.dataset.name = e.target.value; setEditing(null); p.onChange(); }} onKeyDown={(e) => e.key === 'Enter' && (e.target as HTMLInputElement).blur()} />
              : <span>{objName(el, i)}</span>}
            <small className="muted">{WRAPS.find((w) => w.id === wrapOf(el))?.label}</small>
            <button className="icon-btn" title={hidden ? 'Hiện' : 'Ẩn'} onClick={(e) => { e.stopPropagation(); setHidden(el, !hidden); p.onChange(); }}>{hidden ? <EyeOff size={14} /> : <Eye size={14} />}</button>
          </div>
        );
      })}
      <div className="muted small" style={{ marginTop: 8 }}>Bấm để chọn, Ctrl+bấm để chọn thêm, bấm đúp để đổi tên.</div>
    </aside>
  );
}

/** Hộp thoại Bố trí (Vị trí · Ngắt chữ · Kích thước & xoay). */
export function ObjLayoutDialog(p: { el: HTMLElement; zoom: number; onClose: () => void; onDone: () => void }) {
  const z = p.zoom / 100;
  const b = boxOf(p.el, z);
  const PX_MM = 96 / 25.4;
  const [st, setSt] = useState({ wrap: wrapOf(p.el), side: p.el.dataset.side ?? 'left', w: +(b.w / PX_MM).toFixed(1), h: +(b.h / PX_MM).toFixed(1), lock: true, rot: +(p.el.dataset.rot ?? 0), x: +((parseFloat(p.el.style.left) || 0) / PX_MM).toFixed(1), y: +((parseFloat(p.el.style.top) || 0) / PX_MM).toFixed(1) });
  const ratio = b.h / b.w;
  const apply = () => {
    p.el.dataset.side = st.side;
    setWrap(p.el, st.wrap, z);
    setSize(p.el, st.w * PX_MM, st.h * PX_MM);
    rotate(p.el, st.rot, true);
    if (isFloating(p.el)) { p.el.style.left = st.x * PX_MM + 'px'; p.el.style.top = st.y * PX_MM + 'px'; }
    p.onDone();
  };
  const fl = st.wrap === 'behind' || st.wrap === 'front';
  return (
    <Dialog title="Bố trí" onClose={p.onClose} width={520} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={apply}>OK</button></>}>
      <div className="bd-lab">Ngắt chữ quanh đối tượng</div>
      <div className="wrap-grid">
        {WRAPS.map((w) => <button key={w.id} className={'wrap-opt' + (st.wrap === w.id ? ' on' : '')} onClick={() => setSt({ ...st, wrap: w.id })}><span className={'wrap-ic ' + w.id}><i /></span>{w.label}</button>)}
      </div>
      {['square', 'tight', 'through'].includes(st.wrap) && <label className="field">Chữ bao ở<VisualSelect value={st.side} onChange={(v) => setSt({ ...st, side: v })} options={[{ value: 'left', label: 'Bên phải đối tượng (đối tượng nằm trái)', icon: wrapIcon('left') }, { value: 'right', label: 'Bên trái đối tượng (đối tượng nằm phải)', icon: wrapIcon('right') }]} /></label>}
      <div className="bd-lab">Vị trí (mm, tính từ góc trên trái vùng chữ của trang 1)</div>
      <div className="form-grid">
        <label className="field">Ngang<input type="number" step={0.5} disabled={!fl} value={st.x} onChange={(e) => setSt({ ...st, x: +e.target.value })} /></label>
        <label className="field">Dọc<input type="number" step={0.5} disabled={!fl} value={st.y} onChange={(e) => setSt({ ...st, y: +e.target.value })} /></label>
      </div>
      <div className="bd-lab">Kích thước và xoay</div>
      <div className="form-grid">
        <label className="field">Rộng (mm)<input type="number" step={0.5} value={st.w} onChange={(e) => { const w = +e.target.value; setSt({ ...st, w, h: st.lock ? +(w * ratio).toFixed(1) : st.h }); }} /></label>
        <label className="field">Cao (mm)<input type="number" step={0.5} value={st.h} onChange={(e) => { const h = +e.target.value; setSt({ ...st, h, w: st.lock ? +(h / ratio).toFixed(1) : st.w }); }} /></label>
        <label className="check"><input type="checkbox" checked={st.lock} onChange={(e) => setSt({ ...st, lock: e.target.checked })} /> Khóa tỉ lệ</label>
        <label className="field">Xoay (độ)<input type="number" step={1} value={st.rot} onChange={(e) => setSt({ ...st, rot: +e.target.value })} /></label>
      </div>
    </Dialog>
  );
}
