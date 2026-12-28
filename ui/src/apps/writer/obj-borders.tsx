import { useMemo } from 'react';
import { ColorField } from '../../shell/colors';
import { WIDTHS } from './borders';
import { setSideBorder } from './pborder';
import { gridOf } from './TableTools';

/* =====================================================================
   Viền và tô nền của bảng, ô, đoạn văn (thẻ Viền và thẻ Tô nền trong hộp Viền và tô nền).
   Cạnh: t b l r = khung ngoài của vùng, h v = đường trong ngang/dọc, d u = chéo xuống/chéo lên.
   Chỉ cạnh người dùng đổi mới được ghi; cạnh có nhiều kiểu nét khác nhau ('mix') giữ nguyên.
   ===================================================================== */
export type EdgeKey = 't' | 'b' | 'l' | 'r' | 'h' | 'v' | 'd' | 'u';
export type CssLine = 'solid' | 'dotted' | 'dashed' | 'double' | 'ridge' | 'groove' | 'outset' | 'inset';
export type Line = { style: CssLine; color: string; width: number }; // width: pt
export type Edges = Record<EdgeKey, Line | null | 'mix'>;
export type ObjScope = 'cell' | 'table' | 'para';
export type ObjCtx = { table: HTMLTableElement | null; cells: HTMLTableCellElement[]; paras: HTMLElement[] };
export type ObjSetting = 'none' | 'box' | 'all' | 'grid' | 'custom';
export type ObjState = { scope: ObjScope; setting: ObjSetting; pen: Line; edges: Edges; touched: Partial<Record<EdgeKey, true>>; fill: string | null }; // fill: '' = không tô, null = chưa đổi

const KEYS: EdgeKey[] = ['t', 'h', 'b', 'l', 'v', 'r', 'd', 'u'];
const NAMES: Record<EdgeKey, string> = { t: 'Viền trên', h: 'Viền trong ngang', b: 'Viền dưới', l: 'Viền trái', v: 'Viền trong dọc', r: 'Viền phải', d: 'Viền chéo xuống', u: 'Viền chéo lên' };
const STYLES: [CssLine, string][] = [['solid', 'Nét liền'], ['dotted', 'Nét chấm'], ['dashed', 'Nét gạch'], ['double', 'Nét đôi'], ['ridge', 'Nổi 3-D'], ['groove', 'Chìm 3-D'], ['outset', 'Lồi'], ['inset', 'Lõm']];
const SD = { t: 'top', b: 'bottom', l: 'left', r: 'right' } as const;
type Side = (typeof SD)[keyof typeof SD];
const OPP: Record<Side, Side> = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' };
const hexOf = (c: string) => { const m = c.match(/\d+/g); return m ? '#' + m.slice(0, 3).map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase() : '#000000'; };
const same = (a: Line | null, b: Line | null) => (!a || !b ? a === b : a.style === b.style && a.width === b.width && a.color.toUpperCase() === b.color.toUpperCase());

/** viền đang có ở một cạnh; đọc bề dày ghi trong tệp (pt), không có thì theo màn hình */
function lineOf(el: HTMLElement, sd: Side): Line | null {
  const cs = getComputedStyle(el), style = cs.getPropertyValue(`border-${sd}-style`), w = el.style.getPropertyValue(`border-${sd}-width`) || cs.getPropertyValue(`border-${sd}-width`);
  if (!style || style === 'none' || style === 'hidden' || !parseFloat(w)) return null;
  const pt = (w.endsWith('pt') ? parseFloat(w) : w === '1px' ? 0.5 : (parseFloat(w) * 72) / 96) / (style === 'double' ? 3 : 1);
  return { style: STYLES.some(([k]) => k === style) ? (style as CssLine) : 'solid', color: hexOf(cs.getPropertyValue(`border-${sd}-color`)), width: WIDTHS.reduce((a, x) => (Math.abs(x - pt) < Math.abs(a - pt) ? x : a), WIDTHS[0]) };
}
/** đường kẻ giữa các đoạn cùng khung (data-bxb = "bề dày kiểu màu,khoảng cách") */
const btwOf = (p: HTMLElement): Line | null => { const m = /^([\d.]+)pt (\w+) (#\w+)/.exec(p.dataset.bxb ?? ''); return m ? { style: m[2] as CssLine, color: m[3].toUpperCase(), width: +m[1] / (m[2] === 'double' ? 3 : 1) } : null; };
export const cellsOf = (c: ObjCtx, scope: ObjScope) => (scope === 'table' && c.table ? [...gridOf(c.table).pos.keys()] : c.cells);

/** gọi f cho từng cạnh của từng ô trong vùng */
function eachSide(t: HTMLTableElement, cells: HTMLTableCellElement[], f: (c: HTMLTableCellElement, sd: Side, key: EdgeKey, next: { el: HTMLTableCellElement; inside: boolean }[]) => void) {
  const { grid, pos } = gridOf(t), bx = cells.map((c) => pos.get(c)!).filter(Boolean); if (!bx.length) return;
  const R0 = Math.min(...bx.map((b) => b.r0)), R1 = Math.max(...bx.map((b) => b.r1)), C0 = Math.min(...bx.map((b) => b.c0)), C1 = Math.max(...bx.map((b) => b.c1));
  for (const c of cells) {
    const b = pos.get(c); if (!b) continue;
    (['top', 'bottom', 'left', 'right'] as Side[]).forEach((sd) => {
      const hz = sd === 'top' || sd === 'bottom', out = { top: b.r0 === R0, bottom: b.r1 === R1, left: b.c0 === C0, right: b.c1 === C1 }[sd];
      const near = new Map<HTMLTableCellElement, boolean>();
      const add = (n?: HTMLTableCellElement | null) => { if (!n || n === c) return; const q = pos.get(n)!; near.set(n, hz ? q.c0 >= b.c0 && q.c1 <= b.c1 : q.r0 >= b.r0 && q.r1 <= b.r1); };
      if (hz) for (let k = b.c0; k <= b.c1; k++) add(grid[sd === 'top' ? b.r0 - 1 : b.r1 + 1]?.[k]); else for (let k = b.r0; k <= b.r1; k++) add(grid[k]?.[sd === 'left' ? b.c0 - 1 : b.c1 + 1]);
      f(c, sd, out ? (sd[0] as EdgeKey) : hz ? 'h' : 'v', [...near].map(([el, inside]) => ({ el, inside })));
    });
  }
}
const NONE: Edges = { t: null, b: null, l: null, r: null, h: null, v: null, d: null, u: null };
/** những cạnh dùng được của vùng */
export const hasEdge = (c: ObjCtx, scope: ObjScope, k: EdgeKey) => {
  if (scope === 'para') return k === 'h' ? c.paras.length > 1 : k !== 'v' && k !== 'd' && k !== 'u';
  if (k !== 'h' && k !== 'v') return true;
  let on = false; if (c.table) eachSide(c.table, cellsOf(c, scope), (_c, _s, key) => { on ||= key === k; }); return on;
};
function readEdges(c: ObjCtx, scope: ObjScope): Edges {
  const got = new Map<EdgeKey, Line | null | 'mix'>();
  const put = (k: EdgeKey, v: Line | null) => { const o = got.get(k); got.set(k, o === undefined ? v : o === 'mix' || !same(o, v) ? 'mix' : o); };
  if (scope === 'para') {
    c.paras.forEach((p, i) => { if (!i) put('t', lineOf(p, 'top')); if (i === c.paras.length - 1) put('b', lineOf(p, 'bottom')); if (i) put('h', btwOf(p)); put('l', lineOf(p, 'left')); put('r', lineOf(p, 'right')); });
  } else if (c.table) {
    const cells = cellsOf(c, scope);
    eachSide(c.table, cells, (el, sd, k, near) => { let v = lineOf(el, sd); if (!v) for (const n of near) { v = lineOf(n.el, OPP[sd]); if (v) break; } put(k, v); });
    for (const el of cells) { const g = el.dataset.diag, ln = diagLine(el); put('d', g === 'down' || g === 'both' ? ln : null); put('u', g === 'up' || g === 'both' ? ln : null); }
  }
  return { ...NONE, ...Object.fromEntries(got) };
}
/** nét chéo của ô: màu và bề dày ghi trong --dgc, --dgw */
export function diagLine(el: HTMLElement): Line { return { style: 'solid', color: el.style.getPropertyValue('--dgc') || '#000000', width: parseFloat(el.style.getPropertyValue('--dgw')) || 0.5 }; }

const uses = (e: Edges, ...k: EdgeKey[]) => k.map((x) => e[x]);
function settingOf(e: Edges, scope: ObjScope): ObjSetting {
  const o = uses(e, 't', 'b', 'l', 'r'), i = uses(e, 'h', 'v'), all = [...o, ...i, e.d, e.u];
  if (all.every((x) => x === null)) return 'none';
  if (e.d || e.u || o.some((x) => !x || x === 'mix' || !same(x, o[0] as Line))) return 'custom';
  if (i.every((x) => x === null)) return 'box';
  if (scope !== 'para' && i.every((x) => x && x !== 'mix')) return i.every((x) => same(x as Line, o[0] as Line)) ? 'all' : 'grid';
  return 'custom';
}
export function initObj(c: ObjCtx, scope0?: ObjScope): ObjState {
  const whole = c.table && c.cells.length > 1 && c.cells.length === gridOf(c.table).pos.size;
  const scope = scope0 ?? (!c.table ? 'para' : c.cells.length > 1 && !whole ? 'cell' : 'table');
  const edges = readEdges(c, scope), cur = Object.values(edges).find((x) => x && x !== 'mix') as Line | undefined;
  return { scope, setting: settingOf(edges, scope), pen: cur ?? { style: 'solid', color: '#000000', width: 0.5 }, edges, touched: {}, fill: null };
}
const isBox = (k: EdgeKey) => k === 't' || k === 'b' || k === 'l' || k === 'r';
/** áp thiết lập có sẵn (Không, Hộp, Tất cả, Lưới) với nét đang chọn */
function withSetting(s: ObjState, setting: ObjSetting, c: ObjCtx): ObjState {
  if (setting === 'custom') return { ...s, setting };
  const edges = { ...s.edges }, touched = { ...s.touched }, thin: Line = { ...s.pen, style: 'solid', width: Math.min(0.5, s.pen.width) }, pen = setting === 'grid' && s.pen.width < 1.5 ? { ...s.pen, width: 1.5 } : s.pen;
  for (const k of KEYS) if (hasEdge(c, s.scope, k) || k === 'h' || k === 'v') {
    edges[k] = setting === 'none' ? null : isBox(k) ? pen : k === 'd' || k === 'u' ? null : setting === 'all' ? pen : setting === 'grid' ? thin : null;
    touched[k] = true;
  }
  return { ...s, setting, pen, edges, touched };
}
/** đổi nét (kiểu, màu, dày): đang ở Hộp/Tất cả/Lưới thì cả thiết lập theo nét mới; Tùy chỉnh thì chỉ các cạnh bấm sau đó */
function withPen(s: ObjState, o: Partial<Line>, c: ObjCtx): ObjState { const n = { ...s, pen: { ...s.pen, ...o } }; return s.setting === 'none' || s.setting === 'custom' ? { ...n, setting: s.setting === 'none' ? 'custom' : s.setting } : withSetting(n, s.setting, c); }
function toggleEdge(s: ObjState, k: EdgeKey): ObjState {
  const now = s.edges[k], v = now && now !== 'mix' && same(now, s.pen) ? null : s.pen;
  return { ...s, setting: 'custom', edges: { ...s.edges, [k]: v }, touched: { ...s.touched, [k]: true } };
}

export function applyObj(c: ObjCtx, s: ObjState) {
  const css = (l: Line | null) => (l ? `${l.style === 'double' ? l.width * 3 : l.width}pt ${l.style} ${l.color}` : 'none');
  const val = (k: EdgeKey): Line | null | undefined => { const v = s.edges[k]; return s.touched[k] && v !== 'mix' ? v : undefined; };
  if (s.scope === 'para') {
    const px = (l: Line | null) => (l ? `${+((l.style === 'double' ? l.width * 3 : l.width) * (96 / 72)).toFixed(3)}px ${l.style} ${l.color}` : null);
    // mọi đoạn cùng ghi một bộ viền: các đoạn liền nhau hiện thành một khung (para-box.ts); đường giữa các đoạn ghi riêng
    c.paras.forEach((p) => { (['t', 'b', 'l', 'r'] as const).forEach((k) => { const v = val(k); if (v !== undefined) setSideBorder(p, SD[k], px(v)); }); const h = val('h'); if (h === null) delete p.dataset.bxb; else if (h) p.dataset.bxb = css(h) + ',1'; });
    if (s.fill !== null) c.paras.forEach((p) => { p.style.background = s.fill!; });
    return;
  }
  if (!c.table) return;
  const cells = cellsOf(c, s.scope);
  eachSide(c.table, cells, (el, sd, k, near) => {
    const v = val(k); if (v === undefined) return;
    el.style.setProperty('border-' + sd, css(v));
    // bảng gộp viền: cạnh đối diện của ô kề phải theo cùng, không thì nét dày hơn của ô kề vẫn hiện
    near.forEach((n) => { if (!v || n.inside) n.el.style.setProperty('border-' + OPP[sd], css(v)); });
  });
  const d = val('d'), u = val('u');
  if (d !== undefined || u !== undefined) cells.forEach((el) => {
    const g = el.dataset.diag, dn = d === undefined ? g === 'down' || g === 'both' : !!d, up = u === undefined ? g === 'up' || g === 'both' : !!u, ln = d || u; delete el.dataset.bd0;
    if (dn || up) el.dataset.diag = dn && up ? 'both' : dn ? 'down' : 'up'; else delete el.dataset.diag;
    if (ln) { el.style.setProperty('--dgc', ln.color); el.style.setProperty('--dgw', ln.width + 'pt'); } else if (!dn && !up) { el.style.removeProperty('--dgc'); el.style.removeProperty('--dgw'); }
  });
  if (s.scope === 'table' && Object.keys(s.touched).length) c.table.removeAttribute('data-nb');
  if (s.fill !== null) cells.forEach((el) => {
    el.style.background = ''; el.style.backgroundColor = s.fill!; if (!s.fill && getComputedStyle(el).backgroundColor !== 'rgba(0, 0, 0, 0)') el.style.backgroundColor = 'transparent';
    el.querySelectorAll<HTMLElement>('p,h1,h2,h3,h4,h5,h6,li').forEach((b) => { if (b.closest('td,th') === el && b.style.backgroundColor) { b.style.background = ''; b.style.backgroundColor = ''; } });
  });
}

/* ---------- giao diện ---------- */
const lineCss = (l: Line) => ({ borderTop: `${Math.max(1, Math.round(l.width * (l.style === 'double' ? 3 : 1) * 1.333))}px ${l.style} ${l.color}` });
/** đường vẽ trong hình xem trước */
function Seg({ l, x1, y1, x2, y2 }: { l: Line | 'mix'; x1: number; y1: number; x2: number; y2: number }) {
  const m = l === 'mix', w = m ? 1 : Math.max(1, Math.round(l.width * 1.333)), c = m ? '#94a3b8' : l.color, dash = m ? undefined : l.style === 'dotted' ? `${w} ${w}` : l.style === 'dashed' ? `${w * 3} ${w * 2}` : undefined;
  if (!m && l.style === 'double') { const o = x1 === x2 ? [1.5, 0] : [0, 1.5]; return <>{[-1, 1].map((k) => <line key={k} x1={x1 + o[0] * k} x2={x2 + o[0] * k} y1={y1 + o[1] * k} y2={y2 + o[1] * k} stroke={c} />)}</>; }
  return <line x1={x1} y1={y1} x2={x2} y2={y2} stroke={c} strokeWidth={w} strokeDasharray={dash} shapeRendering={x1 === x2 || y1 === y2 ? 'crispEdges' : undefined} />;
}
const BOX: Record<EdgeKey, [number, number, number, number]> = { t: [20, 18, 170, 18], b: [20, 142, 170, 142], l: [20, 18, 20, 142], r: [170, 18, 170, 142], h: [20, 80, 170, 80], v: [95, 18, 95, 142], d: [20, 18, 170, 142], u: [20, 142, 170, 18] };
function EdgeIcon({ k }: { k: EdgeKey }) {
  const p: Record<EdgeKey, string> = { t: 'M2 2.5h13', b: 'M2 14.5h13', l: 'M2.5 2v13', r: 'M14.5 2v13', h: 'M2 8.5h13', v: 'M8.5 2v13', d: 'M2.5 2.5l12 12', u: 'M2.5 14.5l12-12' };
  return <svg width="17" height="17" viewBox="0 0 17 17" aria-hidden><path d="M2.5 2.5h12v12h-12zM8.5 2.5v12M2.5 8.5h12" fill="none" stroke="#94a3b8" strokeDasharray="1 2" /><path d={p[k]} stroke="#000" strokeWidth={1.6} /></svg>;
}
function Preview({ c, s, on }: { c: ObjCtx; s: ObjState; on: (k: EdgeKey) => void }) {
  const ok = useMemo(() => Object.fromEntries(KEYS.map((k) => [k, hasEdge(c, s.scope, k)])) as Record<EdgeKey, boolean>, [c, s.scope]);
  const quad = s.scope !== 'para' ? [[ok.v ? [28, 88] : [28, 162]], [ok.v ? [103, 162] : null]].flat().filter(Boolean) as number[][] : [[28, 162]];
  const rows = ok.h ? [[26, 74], [88, 136]] : [[26, 136]];
  const btn = (k: EdgeKey) => <button key={k} type="button" className={'ob-e' + (s.edges[k] && s.edges[k] !== 'mix' ? ' on' : '')} disabled={!ok[k]} title={NAMES[k]} aria-label={NAMES[k]} aria-pressed={!!s.edges[k]} onClick={() => on(k)}><EdgeIcon k={k} /></button>;
  return (
    <div className="ob-prev">
      <div className="ob-side">{(['t', 'h', 'b'] as const).map(btn)}</div>
      <svg width="190" height="160" viewBox="0 0 190 160" className="ob-svg">
        <rect x="20" y="18" width="150" height="124" fill={s.fill || '#fff'} />
        {rows.map(([y0, y1]) => quad.map(([x0, x1]) => Array.from({ length: Math.floor((y1 - y0) / 9) }, (_, i) => <rect key={`${y0}${x0}${i}`} x={x0} y={y0 + 3 + i * 9} width={i === Math.floor((y1 - y0) / 9) - 1 ? (x1 - x0) * 0.6 : x1 - x0} height="3" fill="#cbd5e1" />)))}
        {KEYS.map((k) => ok[k] && s.edges[k] && <Seg key={k} l={s.edges[k] as Line | 'mix'} {...{ x1: BOX[k][0], y1: BOX[k][1], x2: BOX[k][2], y2: BOX[k][3] }} />)}
        {KEYS.filter((k) => k !== 'd' && k !== 'u' && ok[k]).map((k) => <line key={'z' + k} data-edge={k} x1={BOX[k][0]} y1={BOX[k][1]} x2={BOX[k][2]} y2={BOX[k][3]} stroke="transparent" strokeWidth="14" style={{ cursor: 'pointer' }} pointerEvents="stroke" onClick={() => on(k)}><title>{NAMES[k]}</title></line>)}
      </svg>
      <div className="ob-bot">{(['d', 'l', 'v', 'r', 'u'] as const).map(btn)}</div>
    </div>
  );
}
function ScopeSelect({ c, s, set }: { c: ObjCtx; s: ObjState; set: (s: ObjState) => void }) {
  return (
    <label className="field">Áp dụng cho
      <select value={s.scope} onChange={(e) => { const scope = e.target.value as ObjScope, n = initObj(c, scope); /* cạnh đã chọn theo thiết lập sẵn mang sang vùng mới */ set({ ...(s.setting !== 'custom' && Object.keys(s.touched).length ? withSetting({ ...n, pen: s.pen }, s.setting === 'all' && scope === 'para' ? 'box' : s.setting, c) : { ...n, pen: s.pen }), fill: s.fill }); }}>
        {c.table && <option value="table">Bảng</option>}
        {c.table && <option value="cell">{c.cells.length > 1 ? `Các ô đang chọn (${c.cells.length})` : 'Ô'}</option>}
        {c.paras.length > 0 && <option value="para">Đoạn văn</option>}
      </select>
    </label>
  );
}

export function ObjBorderPane({ c, s, set }: { c: ObjCtx; s: ObjState; set: (s: ObjState) => void }) {
  const SET: [ObjSetting, string][] = s.scope === 'para' ? [['none', 'Không'], ['box', 'Hộp'], ['custom', 'Tùy chỉnh']] : [['none', 'Không'], ['box', 'Hộp'], ['all', 'Tất cả'], ['grid', 'Lưới'], ['custom', 'Tùy chỉnh']];
  return (
    <div className="bd-grid">
      <div className="bd-col" role="radiogroup" aria-label="Thiết lập">
        <div className="bd-lab">Thiết lập</div>
        {SET.map(([k, l]) => (
          <button key={k} type="button" role="radio" aria-checked={s.setting === k} className={'bd-set' + (s.setting === k ? ' on' : '')} onClick={() => set(withSetting(s, k, c))}>
            <svg width="32" height="32" viewBox="0 0 32 32" aria-hidden shapeRendering="crispEdges">
              <rect x="3.5" y="3.5" width="25" height="25" fill="#fff" stroke={k === 'none' ? '#94a3b8' : '#000'} strokeWidth={k === 'grid' ? 3 : 1} strokeDasharray={k === 'none' || k === 'custom' ? '2 2' : undefined} />
              {(k === 'all' || k === 'grid') && <path d="M16.5 4v24M4 16.5h24" stroke="#000" />}{k === 'custom' && <path d="M3 28.5h26M16.5 4v24" stroke="#000" strokeWidth={1} />}
              {s.scope === 'para' && k === 'box' && <path d="M8 11.5h16M8 16.5h16M8 21.5h10" stroke="#94a3b8" />}
            </svg>{l}
          </button>
        ))}
      </div>
      <div className="bd-col mid">
        <div className="bd-lab">Kiểu nét</div>
        <div className="bd-styles ob-styles" role="radiogroup" aria-label="Kiểu nét">
          {STYLES.map(([k, l]) => <button key={k} type="button" role="radio" aria-checked={s.pen.style === k} title={l} aria-label={l} className={s.pen.style === k ? 'on' : ''} onClick={() => set(withPen(s, { style: k }, c))}><i style={lineCss({ style: k, color: s.pen.color, width: k === 'solid' || k === 'double' ? 0.75 : k === 'dotted' || k === 'dashed' ? 1.5 : 2.25 })} /></button>)}
        </div>
        <div className="bd-row"><label className="field">Màu<ColorField label="Màu nét" none="Tự động (đen)" value={s.pen.color} onChange={(v) => set(withPen(s, { color: v || '#000000' }, c))} /></label></div>
        <div className="bd-lab">Độ dày</div>
        <div className="bd-widths" role="radiogroup" aria-label="Độ dày">
          {WIDTHS.map((w) => <button key={w} type="button" title={`${w.toLocaleString('vi-VN')} pt`} className={s.pen.width === w ? 'on' : ''} onClick={() => set(withPen(s, { width: w }, c))}>
            <svg width={30} height={10} aria-hidden shapeRendering="crispEdges"><line x1={2} x2={28} y1={5} y2={5} stroke={s.pen.color} strokeWidth={Math.max(1, Math.round(w * 1.333))} /></svg><span>{w.toLocaleString('vi-VN')}</span>
          </button>)}
        </div>
      </div>
      <div className="bd-col">
        <div className="bd-lab">Xem trước</div>
        <div className="muted small">Bấm vào cạnh trong hình hoặc các nút để kẻ hay bỏ từng đường.</div>
        <Preview c={c} s={s} on={(k) => set(toggleEdge(s, k))} />
        <ScopeSelect c={c} s={s} set={set} />
      </div>
    </div>
  );
}
export function ObjShadePane({ c, s, set }: { c: ObjCtx; s: ObjState; set: (s: ObjState) => void }) {
  const now = useMemo(() => { const l = (s.scope === 'para' ? c.paras : cellsOf(c, s.scope)).map((e) => getComputedStyle(e).backgroundColor); return l.length && l.every((x) => x === l[0]) && l[0] !== 'rgba(0, 0, 0, 0)' ? hexOf(l[0]) : ''; }, [c, s.scope]);
  const v = s.fill ?? now;
  return (
    <div className="ob-shade">
      <div className="bd-col">
        <div className="bd-lab">Màu nền</div>
        <ColorField label="Màu tô nền" none="Không tô" value={v} onChange={(x) => set({ ...s, fill: x })} />
        <button type="button" className="btn" disabled={!v} onClick={() => set({ ...s, fill: '' })}>Bỏ tô nền</button>
      </div>
      <div className="bd-col">
        <div className="bd-lab">Xem trước</div>
        <svg width="190" height="120" viewBox="0 0 190 120"><rect x="10.5" y="10.5" width="168" height="98" fill={v || '#fff'} stroke="#000" />{[0, 1, 2, 3, 4, 5].map((i) => <rect key={i} x="24" y={24 + i * 13} width={i === 5 ? 80 : 140} height="4" fill="#475569" />)}</svg>
        <ScopeSelect c={c} s={s} set={set} />
      </div>
    </div>
  );
}
