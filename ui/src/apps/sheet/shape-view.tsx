/* Hiện hình vẽ trên trang tính bằng đúng bộ vẽ của Slide: màn hình và bản in dùng chung.
   ShapeObj: hình trên lưới, chọn, dời, đổi cỡ, xoay, gõ chữ; phần đang kéo giữ trong chính nó để trang tính không phải vẽ lại. */
import { memo, useState, type MouseEvent as RMouse, type MutableRefObject } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { GeomSvg, RichText, ShapeBody, shapeRichOf } from '../slide/SlideView';
import { plainOf } from '../slide/rich';
import { richOfPlain } from '../slide/textfmt';
import { resizeBox } from '../slide/ops';
import { inkOn, fillNow } from '../slide/shape-style';
import type { Rich, Shape } from '../slide/model';
import type { LibShape } from '../slide/shape-lib';
import type { Pic } from './model';
import { shapeOfPic } from './drawing';

type Geo = { x: number; y: number; w: number; h: number; rot?: number; flipH?: boolean; flipV?: boolean };
export interface ShapeApi {
  /** bấm vào hình: đổi vùng chọn; trả về false khi chỉ thêm/bớt khỏi nhóm đang chọn */ press(id: string, e: RMouse): boolean;
  move(id: string, dx: number, dy: number): void; geo(id: string, g: Geo): void; edit(id: string | null): void; text(id: string, r: Rich, t?: string): void;
  menu(id: string, e: RMouse): void; /** các hình khác cùng được dời */ mates(id: string): HTMLElement[];
}
const HS: [string, number, number][] = [['nw', -1, -1], ['n', 0, -1], ['ne', 1, -1], ['e', 1, 0], ['se', 1, 1], ['s', 0, 1], ['sw', -1, 1], ['w', -1, 0]];
const drag = (mv: (dx: number, dy: number, ev: MouseEvent) => void, end: () => void, e: RMouse) => {
  const x0 = e.clientX, y0 = e.clientY, mm = (ev: MouseEvent) => mv(ev.clientX - x0, ev.clientY - y0, ev), root = document.documentElement.classList; root.add('obj-drag'); // con trỏ ra ngoài hình không được kéo giãn vùng chọn ô
  const up = () => { root.remove('obj-drag'); window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up); end(); };
  window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up);
};
/** hai đầu của đường kẻ (px theo lưới) */
const endsOf = (g: Geo): [[number, number], [number, number]] => [[g.flipH ? g.x + g.w : g.x, g.flipV ? g.y + g.h : g.y], [g.flipH ? g.x : g.x + g.w, g.flipV ? g.y : g.y + g.h]];

export const ShapeObj = memo(function ShapeObj({ p, on, solo, editing, zoom, x0, y0, api }: { p: Pic; on: boolean; solo: boolean; editing: boolean; zoom: number; x0: number; y0: number; api: MutableRefObject<ShapeApi> }) {
  const [g, setG] = useState<Geo | null>(null);
  const s0 = p.shape!, cur: Geo = g ?? { x: p.x, y: p.y, w: p.w, h: p.h, rot: s0.rot, flipH: s0.flipH, flipV: s0.flipV };
  const q = g ? { ...p, w: cur.w, h: cur.h, shape: { ...s0, rot: cur.rot, flipH: cur.flipH, flipV: cur.flipV } } : p, sh = shapeOfPic(q), line = s0.kind === 'line', r = editing ? shapeRichOf(sh) ?? blankRich(sh) : undefined;
  const same = (a: Geo) => a.x === p.x && a.y === p.y && a.w === p.w && a.h === p.h && (a.rot ?? 0) === (s0.rot ?? 0) && !!a.flipH === !!s0.flipH && !!a.flipV === !!s0.flipV;
  const run = (e: RMouse, f: (dx: number, dy: number, ev: MouseEvent) => Geo) => {
    e.preventDefault(); e.stopPropagation(); if (e.button) return; let last: Geo | null = null; const a = api.current;
    drag((dx, dy, ev) => { last = f(dx / zoom, dy / zoom, ev); setG(last); }, () => { if (last && !same(last)) a.geo(p.id, last); setG(null); }, e);
  };
  const down = (e: RMouse) => {
    if (editing) { e.stopPropagation(); return; }
    e.preventDefault(); e.stopPropagation(); if (!api.current.press(p.id, e) || e.button) return;
    let dx = 0, dy = 0, mates: HTMLElement[] | null = null; const a = api.current;
    drag((x, y, ev) => {
      if (!mates) { if (Math.hypot(x, y) < 3) return; mates = a.mates(p.id); }
      dx = Math.max(-cur.x, x / zoom); dy = Math.max(-cur.y, y / zoom); if (ev.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) dy = 0; else dx = 0; }
      setG({ ...cur, x: cur.x + dx, y: cur.y + dy }); mates.forEach((m) => { m.style.translate = `${dx}px ${dy}px`; });
    }, () => { mates?.forEach((m) => { m.style.translate = ''; }); if (Math.round(dx) || Math.round(dy)) a.move(p.id, Math.round(dx), Math.round(dy)); setG(null); }, e);
  };
  const turn = (e: RMouse) => {
    const b = (e.currentTarget.parentElement as HTMLElement).getBoundingClientRect(), cx = b.left + b.width / 2, cy = b.top + b.height / 2;
    run(e, (_x, _y, ev) => { let a = (Math.atan2(ev.clientX - cx, cy - ev.clientY) * 180) / Math.PI; a = ev.shiftKey ? Math.round(a / 15) * 15 : Math.abs(a % 90) < 3 || Math.abs(a % 90) > 87 ? Math.round(a / 90) * 90 : Math.round(a); return { ...cur, rot: ((a % 360) + 360) % 360 || undefined }; });
  };
  const pull = (i: 0 | 1) => (e: RMouse) => run(e, (dx, dy, ev) => {
    const t = endsOf(cur), k = t[i], o = t[1 - i]; let x = Math.max(0, k[0] + dx), y = Math.max(0, k[1] + dy);
    if (ev.shiftKey || Math.abs(x - o[0]) < 4) { if (Math.abs(x - o[0]) < Math.abs(y - o[1])) x = o[0]; } if (ev.shiftKey || Math.abs(y - o[1]) < 4) { if (Math.abs(y - o[1]) <= Math.abs(x - o[0])) y = o[1]; }
    const [a, b] = i ? [o, [x, y]] : [[x, y], o]; return { x: Math.min(a[0], b[0]), y: Math.min(a[1], b[1]), w: Math.abs(a[0] - b[0]), h: Math.abs(a[1] - b[1]), flipH: b[0] < a[0] || undefined, flipV: b[1] < a[1] || undefined };
  });
  const knobs = on && solo && !editing;
  return (
    <div data-pic={p.id} className={'sh-pic shp' + (on ? ' on' : '') + (line ? ' line' : '') + (editing ? ' editing' : '')} style={{ left: x0 + cur.x, top: y0 + cur.y, width: cur.w, height: cur.h, rotate: cur.rot ? `${cur.rot}deg` : undefined }}
      onMouseDown={down} onContextMenu={(e) => { if (editing) return; e.preventDefault(); e.stopPropagation(); api.current.menu(p.id, e); }}
      onDoubleClick={(e) => { e.stopPropagation(); if (!line && !s0.kids && s0.kind !== 'image') api.current.edit(p.id); }}
      onKeyDown={editing ? (e) => { if (e.key === 'Escape') { e.preventDefault(); (e.target as HTMLElement).blur(); } if (!(e.ctrlKey || e.metaKey) || /^[abciuvxyz]$/i.test(e.key)) e.stopPropagation(); } : undefined}>
      {editing && r ? <><GeomSvg sh={sh} /><RichText r={r} editable autoFocus onDone={(n) => api.current.text(p.id, n, plainOf(n) || undefined)} onExit={() => api.current.edit(null)} /></>
        : line ? <GeomSvg sh={sh} hit={12 / zoom} /> : <ShapeBody sh={sh} />}
      {knobs && line && !cur.rot && ([0, 1] as const).map((i) => { const [a, b] = endsOf(cur)[i]; return <i key={i} className="shp-end" title="Kéo để đổi đầu đường" style={{ left: a - cur.x, top: b - cur.y, scale: `${1 / zoom}` }} onMouseDown={pull(i)} />; })}
      {knobs && (!line || !!cur.rot) && <>
        {HS.map(([k, hx, hy]) => <i key={k} className={'shp-h ' + k} title="Kéo để đổi cỡ (giữ Shift: giữ tỉ lệ)" style={{ left: `${(hx + 1) * 50}%`, top: `${(hy + 1) * 50}%`, scale: `${1 / zoom}` }} onMouseDown={(e) => run(e, (dx, dy, ev) => ({ ...cur, ...resizeBox(cur, hx, hy, dx, dy, ev.shiftKey || s0.kind === 'image', 6) }))} />)}
        <i className="shp-rot" title="Kéo để xoay (giữ Shift: từng 15°)" style={{ top: -26 / zoom, scale: `${1 / zoom}` }} onMouseDown={turn} />
      </>}
    </div>
  );
}, (a, b) => a.p === b.p && a.on === b.on && a.solo === b.solo && a.editing === b.editing && a.zoom === b.zoom && a.x0 === b.x0 && a.y0 === b.y0);

/** chữ mới trong hình: cỡ 11, giữa hình (hộp văn bản: trên, bên trái) */
export function blankRich(sh: Shape, font = 'Calibri', sz = 11): Rich {
  const box = sh.kind === 'text', { rich } = richOfPlain('', { sz, font, color: box ? '#000000' : inkOn(fillNow(sh)), algn: box ? 'l' : 'ctr', ptPx: 4 / 3, anchor: box ? 't' : 'ctr', ins: [9.6, 4.8, 9.6, 4.8], fit: 'shape', bRaw: `<a:bodyPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" vertOverflow="overflow" horzOverflow="overflow" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="${box ? 't' : 'ctr'}"/>` });
  rich.paras.forEach((p) => { p.own = true; });
  return rich;
}
/** hình mới chèn vào trang tính, tô theo màu chủ đề của sổ */
export function newShape(it: LibShape | 'text', accent: string, font?: string, sz?: number): Shape {
  const b = { id: 's' + Date.now().toString(36), x: 0, y: 0 };
  if (it === 'text') { const sh: Shape = { ...b, kind: 'text', w: 200, h: 60, fill: '#FFFFFF', stroke: '#7F7F7F', prst: 'rect', fillX: { kind: 'solid', c: '#FFFFFF' }, lineX: { c: '#7F7F7F', w: 1 } }; return { ...sh, rich: blankRich(sh, font, sz) }; }
  if (it.kind === 'line') return { ...b, kind: 'line', w: it.w, h: it.h, fill: 'transparent', stroke: '#000000', prst: it.prst, adj: it.adj, fillX: { kind: 'none' }, lineX: { c: '#000000', w: 1.33, ...(it.head ? { head: it.head } : {}), ...(it.tail ? { tail: it.tail } : {}) } };
  const sh: Shape = { ...b, kind: 'rect', w: it.w, h: it.h, fill: accent, stroke: '#1F3864', prst: it.prst, fillX: { kind: 'solid', c: accent }, lineX: { c: '#1F3864', w: 1.33 } };
  return { ...sh, rich: blankRich(sh, font, sz) };
}
/** hình → HTML cho bản in */
export const shapeHtml = (p: Pic): string => renderToStaticMarkup(<ShapeBody sh={shapeOfPic(p)} />);
/** hình → ảnh PNG để dán sang phần mềm khác; không vẽ được chữ (trình duyệt chặn) thì vẽ phần hình */
export async function shapePng(p: Pic): Promise<string> {
  const css = '.rt-box{position:absolute;inset:0;display:flex;flex-direction:column;box-sizing:border-box}.rt{white-space:pre-wrap;overflow-wrap:break-word}.rt.nowrap{white-space:pre}.rt-p{position:relative;margin:0}.sl-kid{position:absolute}svg{display:block}';
  const w = Math.max(2, Math.ceil(p.w)), h = Math.max(2, Math.ceil(p.h)), draw = (html: string) => new Promise<string>((ok, no) => {
    const im = new Image(); im.onerror = () => no(new Error('svg'));
    im.onload = () => { try { const c = document.createElement('canvas'); c.width = w * 2; c.height = h * 2; c.getContext('2d')!.drawImage(im, 0, 0, w * 2, h * 2); ok(c.toDataURL('image/png')); } catch (e) { no(e as Error); } };
    im.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}">${html}</svg>`);
  });
  const sh = shapeOfPic(p);
  try { return await draw(`<foreignObject width="${w}" height="${h}"><div xmlns="http://www.w3.org/1999/xhtml" style="position:relative;width:${w}px;height:${h}px"><style>${css}</style>${renderToStaticMarkup(<ShapeBody sh={sh} />)}</div></foreignObject>`); }
  catch { try { return await draw(renderToStaticMarkup(<GeomSvg sh={sh} />)); } catch { return ''; } }
}
