import { raw, rawA } from '../../i18n/raw';
import { t as t18 } from '../../i18n/core';
import { bendAt, bendTo, hotAt, isConn, lineEnds, lineKind, targets, withEnd, type PhBoxes, type Pt, type Site } from './connect';
import { useEffect, useId, useLayoutEffect, useRef, useState, type CSSProperties, type ReactNode } from 'react';
import { flushSync } from 'react-dom';
import { ImageIcon } from 'lucide-react';
import type { Glue, HF, Layout, Master, Ph, Rich, Shape, SlideSize, SlideT, Stroke } from './model';
import { cmCuts, fillColor, prstPath, type Fill, type Line } from './dml';
import { bulletTexts, paraCss, plainOf, richFromDom, richFromPlain, richPrint, runCss } from './rich';
import { DEFAULT_SIZE, ptPxOf, today } from './model';
import { covered, growRng, ownRich, type CellRng } from './cell-ops';
import { chartSvg } from '../writer/chart';
import { Link2, MessageSquare } from 'lucide-react';
import { MediaEl } from './media-ui';
import { mirrored, outerBox, resizeBox, scaleKids, unionBox, type Box } from './ops';

export type Deck = { master: Master; layouts: Layout[]; hf: HF; size?: SlideSize };
/** rời ô mà chữ không đổi: bỏ thẻ định dạng chờ gõ (Đậm bấm tại con trỏ rồi không gõ gì), để lần sau nút không báo nhầm định dạng đó */
const dropWait = (rt: HTMLElement) => { let hit = false; rt.querySelectorAll('span:not([data-ri])').forEach((x) => { if (!(x.textContent ?? '').replace(/\u200b/g, '')) { x.remove(); hit = true; } }); if (hit) rt.normalize(); };
export const sizeOf = (d: Deck) => d.size ?? DEFAULT_SIZE;
export const chartTheme = (m: Master) => [m.accent, '#3C81B5', '#0F766E', '#b45309', '#6a4ce2', '#ec4647'];

export type PhKey = 'title' | 'body' | 'body2';
/** chữ đang hiển thị của chỗ giữ chỗ: chữ nhiều định dạng đọc từ tệp (đồng bộ với chữ thường nếu sửa ở dàn ý/tìm-thay) hoặc mẫu của bố cục */
export function phRichOf(s: SlideT, key: PhKey, layout?: Layout): Rich | undefined {
  const r = s.phRich?.[key]; if (r) return richFromPlain(r, s[key]);
  const t = layout?.phRich?.[key]; return t ? richFromPlain(t, s[key]) : undefined;
}
export const shapeRichOf = (sh: Shape): Rich | undefined => (sh.rich ? richFromPlain(sh.rich, sh.text ?? '') : undefined);

/** khối chữ nhiều định dạng (neo trên/giữa/dưới, lề trong, dấu đầu dòng, giãn dòng như PowerPoint) */
export function RichText({ r, editable, onDone, onExit, onFocus, paraStyle, autoFocus }: { r: Rich; editable?: boolean; onDone?: (nr: Rich) => void; onExit?: () => void; onFocus?: () => void; paraStyle?: (i: number) => CSSProperties | undefined; autoFocus?: boolean }) {
  const ref = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    if (!autoFocus || !ref.current) return;
    const el = ref.current; el.focus();
    const sel = window.getSelection(); if (sel) { const rg = document.createRange(); rg.selectNodeContents(el); rg.collapse(false); sel.removeAllRanges(); sel.addRange(rg); }
  }, [autoFocus]);
  const bus = bulletTexts(r, editable);
  const [l, t, rr, b] = r.ins;
  const vert = r.vert && r.vert !== 'horz';
  return (
    <div className="rt-box" style={{ justifyContent: r.anchor === 'ctr' ? 'center' : r.anchor === 'b' ? 'flex-end' : 'flex-start', padding: `${t}px ${rr}px ${b}px ${l}px`, writingMode: vert ? 'vertical-rl' : undefined, transform: r.vert === 'vert270' ? 'rotate(180deg)' : undefined }}>
      <div key={richPrint(r)} ref={ref} className={'rt' + (r.wrap ? '' : ' nowrap')} data-k={(r.scale ?? 1) * r.ptPx} contentEditable={editable} suppressContentEditableWarning
        onFocus={onFocus}
        onBlur={(e) => { if (onDone) { const nr = richFromDom(e.currentTarget, r); if (richPrint(nr) !== richPrint(r)) onDone(nr); else dropWait(e.currentTarget); } onExit?.(); }}>
        {r.paras.map((p, i) => {
          const text = p.runs.some((x) => x.t || x.br);
          return (
            <div key={i} data-pi={i} className="rt-p" data-bu={bus[i] ?? undefined} data-bi={bus[i] && p.indent >= 0 ? '1' : undefined} style={{ ...paraCss(r, p, i === 0, bus[i]), ...paraStyle?.(i) }}>
              {text ? p.runs.map((x, j) => (x.br ? <br key={j} /> : <span key={j} data-ri={j} data-href={x.href} style={runCss(r, x)}>{raw(x.t)}</span>)) : <br />}
              {text && p.runs[p.runs.length - 1]?.br && <br />}
            </div>
          );
        })}
      </div>
    </div>
  );
}

/** pha màu với trắng (f = phần trắng) – dải hàng của kiểu bảng mặc định (Medium Style 2: tint 40% / 20% màu nhấn) */
const tint = (hex: string, f: number) => { const m = /^#?([0-9a-f]{6})$/i.exec(hex ?? ''); if (!m) return undefined; const n = parseInt(m[1], 16); const ch = (v: number) => Math.round(v + (255 - v) * f); return `rgb(${ch(n >> 16)}, ${ch((n >> 8) & 255)}, ${ch(n & 255)})`; };
/** tô/viền đang dùng: giữ kiểu gốc (chuyển sắc, ảnh, nét đứt…) khi người dùng chưa đổi màu */
const effFill = (sh: Shape): Fill | undefined => (sh.fillX && (fillColor(sh.fillX) ?? 'transparent') === (sh.fill || 'transparent') ? sh.fillX : !sh.fill || sh.fill === 'transparent' ? undefined : { kind: 'solid', c: sh.fill });
const effLine = (sh: Shape): Line | null => (sh.lineX !== undefined && (sh.lineX ? sh.lineX.c : 'transparent') === sh.stroke ? sh.lineX : sh.stroke && sh.stroke !== 'transparent' ? { c: sh.stroke, w: sh.lineX?.w ?? 2 } : null);
/** hình đọc từ PowerPoint (hình dạng có sẵn, hình tự vẽ, ảnh cắt, đường có mũi tên) */
const KIND_GEOM: Partial<Record<Shape['kind'], string>> = { rect: 'rect', ellipse: 'ellipse', arrow: 'rightArrow', star: 'star5', triangle: 'triangle', line: 'line' };
/** hình chèn trong P.Office cũng vẽ bằng đúng hình dạng sẽ ghi vào tệp – mở lại không đổi dáng */
export const isFileGeom = (sh: Shape) => sh.fillX !== undefined || sh.lineX !== undefined || !!sh.kids || sh.kind in KIND_GEOM;
function Marker({ id, type, c }: { id: string; type: string; c: string }) {
  const d = type === 'oval' ? undefined : type === 'diamond' ? 'M0,5 L5,0 L10,5 L5,10 Z' : type === 'stealth' ? 'M0,0 L10,5 L0,10 L3,5 Z' : type === 'arrow' ? 'M0,0 L10,5 L0,10' : 'M0,0 L10,5 L0,10 Z';
  return (
    <marker id={id} viewBox="0 0 10 10" refX={type === 'oval' || type === 'diamond' ? 5 : 9} refY="5" markerWidth="3.2" markerHeight="3.2" orient="auto-start-reverse" markerUnits="strokeWidth">
      {d ? <path d={d} fill={type === 'arrow' ? 'none' : c} stroke={type === 'arrow' ? c : 'none'} strokeWidth={type === 'arrow' ? 1.6 : 0} /> : <circle cx="5" cy="5" r="4.5" fill={c} />}
    </marker>
  );
}
export function GeomSvg({ sh, hit }: { sh: Shape; /** bề dày vùng bấm quanh đường kẻ (px) khi soạn */ hit?: number }) {
  const gid = 'g' + useId().replace(/[^a-zA-Z0-9]/g, '');
  const w = Math.max(1, sh.w), h = Math.max(1, sh.h);
  const line = effLine(sh);
  const flip = sh.flipH || sh.flipV ? `scale(${sh.flipH ? -1 : 1}, ${sh.flipV ? -1 : 1})` : undefined;
  const svgStyle: CSSProperties = { overflow: 'visible', transform: flip, filter: sh.shadow };
  const geo = sh.path ? { d: sh.path, open: false as boolean | undefined, inner: undefined as string | undefined, nb: undefined as 0 | 1 | undefined } : prstPath(sh.prst ?? KIND_GEOM[sh.kind] ?? 'rect', w, h, sh.adj);
  const pathT = sh.path ? `scale(${w / 1000} ${h / 1000})` : undefined;
  const strokeProps = line ? { stroke: line.c, strokeWidth: line.cm ? Math.max(3, line.w) : line.w, strokeDasharray: line.dash, strokeLinecap: line.cap ?? 'butt', strokeLinejoin: 'round' as const, vectorEffect: sh.path ? 'non-scaling-stroke' as const : undefined } : { stroke: 'none' };
  if (sh.kind === 'image' && sh.src) {
    const [l, t, r, b] = sh.crop ?? [0, 0, 0, 0];
    const W = w / (1 - l - r || 1), H = h / (1 - t - b || 1);
    const clip = (sh.prst ?? 'rect') !== 'rect';
    return (
      <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={{ ...svgStyle, overflow: 'hidden' }}>
        {clip && <defs><clipPath id={gid}><path d={geo.d} /></clipPath></defs>}
        <image href={sh.src} x={-l * W} y={-t * H} width={W} height={H} preserveAspectRatio="none" clipPath={clip ? `url(#${gid})` : undefined} />
        {line && <path d={geo.d} fill="none" {...strokeProps} />}
      </svg>
    );
  }
  const fill = geo.open ? undefined : effFill(sh);
  let fillAttr = 'none';
  let def: ReactNode = null;
  if (fill?.kind === 'solid') fillAttr = fill.c;
  else if (fill?.kind === 'grad') {
    const stops = fill.stops.map(([pos, c], i) => <stop key={i} offset={pos} stopColor={c} />);
    def = fill.path ? <radialGradient id={gid} cx="50%" cy="50%" r="70%">{stops}</radialGradient> : <linearGradient id={gid} gradientTransform={`rotate(${fill.ang}, 0.5, 0.5)`}>{stops}</linearGradient>;
    fillAttr = `url(#${gid})`;
  } else if (fill?.kind === 'img') {
    def = <pattern id={gid} patternUnits="userSpaceOnUse" width={w} height={h}><image href={fill.src} width={w} height={h} preserveAspectRatio="none" /></pattern>;
    fillAttr = `url(#${gid})`;
  }
  // đường kẻ nằm ngang/thẳng đứng có khung cao hoặc rộng bằng 0: vẽ theo cỡ thật
  const isLine = sh.kind === 'line' && !sh.path; if (isLine) geo.d = prstPath(sh.prst ?? 'line', sh.w, sh.h, sh.adj).d;
  const main = <path d={geo.d} transform={pathT} fill={line?.cm ? 'none' : fillAttr} {...(geo.nb === 1 ? { stroke: 'none' } : strokeProps)} markerStart={line?.head ? `url(#${gid}h)` : undefined} markerEnd={line?.tail ? `url(#${gid}t)` : undefined} />;
  return (
    <svg {...(isLine ? { width: w, height: h } : { width: '100%', height: '100%' })} viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={isLine ? { ...svgStyle, display: 'block', transformOrigin: `${sh.w / 2}px ${sh.h / 2}px` } : svgStyle}>
      {hit && isLine && <path className="ln-hit" d={geo.d} fill="none" stroke="transparent" strokeWidth={Math.max(hit, (line?.w ?? 0) + 4)} />}
      <defs>{def}{line?.head && <Marker id={gid + 'h'} type={line.head} c={line.c} />}{line?.tail && <Marker id={gid + 't'} type={line.tail} c={line.c} />}</defs>
      {line?.cm && <>
        <mask id={gid + 'c'} maskUnits="userSpaceOnUse" x={-w - 99} y={-h - 99} width={3 * w + 198} height={3 * h + 198}><rect x={-w - 99} y={-h - 99} width={3 * w + 198} height={3 * h + 198} fill="#fff" />{cmCuts(line).map(([cw, c], i) => <path key={i} d={geo.d} transform={pathT} fill="none" {...strokeProps} stroke={c} strokeWidth={cw} />)}</mask>
        <path d={geo.d} transform={pathT} fill={fillAttr} stroke="none" />
      </>}
      {line?.cm ? <g mask={`url(#${gid}c)`}>{main}</g> : main}
      {geo.inner && (line || geo.nb === undefined) && <path d={geo.inner} fill="none" {...(line ? strokeProps : { stroke: 'rgba(0,0,0,.35)', strokeWidth: 1 })} />}
    </svg>
  );
}
/** nội dung một đối tượng trong khung của nó: hình + chữ (dùng cho hình trang trí, hình trong nhóm) */
export function ShapeBody({ sh }: { sh: Shape }) {
  const r = shapeRichOf(sh);
  return (
    <>
      {sh.kids ? mirrored(sh).kids!.map((k) => (
        <div key={k.id} className="sl-kid" style={{ left: k.x, top: k.y, width: k.w, height: k.h, transform: k.rot ? `rotate(${k.rot}deg)` : undefined }}><ShapeBody sh={k} /></div>
      )) : isFileGeom(sh) ? <GeomSvg sh={sh} /> : <ShapeSvg sh={sh} />}
      {r && sh.text ? <RichText r={r} /> : sh.text && !sh.kids ? <span className={'sl-shape-text' + (sh.kind === 'text' ? ' free' : '')} style={shapeTextStyle(sh)}>{raw(sh.text)}</span> : null}
    </>
  );
}

export function ShapeSvg({ sh, selected }: { sh: Shape; selected?: boolean }) {
  return (
    <svg width="100%" height="100%" viewBox={`0 0 ${sh.w} ${sh.h}`} preserveAspectRatio="none">
      {sh.kind === 'rect' && <rect x="2" y="2" width={sh.w - 4} height={sh.h - 4} rx="6" fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'text' && <rect x="1" y="1" width={sh.w - 2} height={sh.h - 2} fill={sh.fill || 'transparent'} stroke={sh.stroke && sh.stroke !== 'transparent' ? sh.stroke : selected ? '#94a3b8' : 'transparent'} strokeWidth={sh.stroke && sh.stroke !== 'transparent' ? 2 : 1} strokeDasharray={sh.stroke && sh.stroke !== 'transparent' ? undefined : '4'} />}
      {sh.kind === 'ellipse' && <ellipse cx={sh.w / 2} cy={sh.h / 2} rx={sh.w / 2 - 2} ry={sh.h / 2 - 2} fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'triangle' && <polygon points={`${sh.w / 2},3 ${sh.w - 3},${sh.h - 3} 3,${sh.h - 3}`} fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'arrow' && <polygon points={`2,${sh.h * 0.3} ${sh.w * 0.65},${sh.h * 0.3} ${sh.w * 0.65},2 ${sh.w - 2},${sh.h / 2} ${sh.w * 0.65},${sh.h - 2} ${sh.w * 0.65},${sh.h * 0.7} 2,${sh.h * 0.7}`} fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'star' && <polygon points={Array.from({ length: 10 }, (_, i) => { const r = i % 2 ? 0.4 : 1; const a = (Math.PI / 5) * i - Math.PI / 2; return `${sh.w / 2 + Math.cos(a) * r * (sh.w / 2 - 3)},${sh.h / 2 + Math.sin(a) * r * (sh.h / 2 - 3)}`; }).join(' ')} fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'line' && <line x1="0" y1={sh.h / 2} x2={sh.w} y2={sh.h / 2} stroke={sh.stroke === 'transparent' ? '#000000' : sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'image' && (sh.src ? <image href={sh.src} width={sh.w} height={sh.h} preserveAspectRatio="none" /> : <rect width={sh.w} height={sh.h} fill="#e2e8f0" />)}
      {sh.kind === 'keep' && <rect x="1" y="1" width={sh.w - 2} height={sh.h - 2} fill="rgba(241,245,249,.7)" stroke="#94a3b8" strokeDasharray="6 4" />}
    </svg>
  );
}

/** nét bút giữ lại sau trình chiếu → hình tự vẽ trên trang: chọn, dời, xóa được và lưu cùng tệp */
export function inkShape(s: Stroke, id: string, n: number): Shape {
  const xs = s.pts.map((p) => p[0]), ys = s.pts.map((p) => p[1]); const x = Math.min(...xs), y = Math.min(...ys), w = Math.max(1, Math.max(...xs) - x), h = Math.max(1, Math.max(...ys) - y);
  const m = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(s.color); const c = s.tool === 'hl' && m ? `rgba(${m.slice(1).map((v) => parseInt(v, 16)).join(',')},0.4)` : s.color;
  const pts = s.pts.length > 1 ? s.pts : [s.pts[0], [s.pts[0][0] + 1, s.pts[0][1]] as [number, number]];
  const path = pts.map(([a, b], i) => `${i ? 'L' : 'M'}${+(((a - x) / w) * 1000).toFixed(1)},${+(((b - y) / h) * 1000).toFixed(1)}`).join(' ');
  return { id, kind: 'rect', x, y, w, h, fill: 'transparent', stroke: c, name: `Nét bút ${n}`, prst: 'custom', path, fillX: { kind: 'none' }, lineX: { c, w: s.tool === 'hl' ? 18 : 3, cap: 'round' } };
}
export function InkLayer({ strokes, size = DEFAULT_SIZE }: { strokes: Stroke[]; size?: SlideSize }) {
  return (
    <svg className="ink" width={size.w} height={size.h} viewBox={`0 0 ${size.w} ${size.h}`}>
      {strokes.map((s, i) => (
        <polyline key={i} points={s.pts.map((p) => p.join(',')).join(' ')} fill="none" stroke={s.color} strokeWidth={s.tool === 'hl' ? 18 : 3} strokeOpacity={s.tool === 'hl' ? 0.4 : 1} strokeLinecap="round" strokeLinejoin="round" />
      ))}
    </svg>
  );
}

/** Nền + đồ họa của Master (dải màu nhấn, logo) và chân trang */
export function MasterDecor({ deck, layout, num, slideIsTitle, hf }: { deck: Deck; layout: Layout; num?: number; slideIsTitle?: boolean; hf?: HF }) {
  const m = deck.master;
  const h = hf ?? deck.hf;
  const showHF = layout.showFooter && !(h.notOnTitle && slideIsTitle);
  const foot: CSSProperties = { color: m.textColor, fontFamily: m.bodyFont };
  return (
    <>
      {!layout.hideBg && m.showBar && <div className="sl-bar" style={{ background: m.accent, top: layout.kind === 'section' ? 210 : layout.kind === 'title' ? 120 : 60 }} />}
      {!layout.hideBg && m.showLogo && m.logo && <div className="sl-logo" style={{ color: m.accent, fontFamily: m.titleFont }}>{m.logo}</div>}
      {showHF && (
        <>
          {h.date && <div className="sl-foot l" style={foot}>{h.dateAuto ? today() : raw(h.dateFixed)}</div>}
          {h.footer && <div className="sl-foot c" style={foot}>{raw(h.footerText)}</div>}
          {h.num && <div className="sl-foot r" style={foot}>{num ?? '‹#›'}</div>}
        </>
      )}
    </>
  );
}

/** Kiểu chữ trong hình khối (đọc từ tệp hoặc mặc định) */
export function shapeTextStyle(sh: Shape): CSSProperties {
  return {
    color: sh.textColor, fontSize: sh.textSize ? `calc(${sh.textSize}px * var(--ptpx, 1))` : undefined, fontFamily: sh.font, fontWeight: sh.bold ? 700 : undefined, fontStyle: sh.italic ? 'italic' : undefined,
    textAlign: sh.textAlign, justifyContent: sh.textAlign === 'left' ? 'flex-start' : sh.textAlign === 'right' ? 'flex-end' : undefined,
  };
}

export function phStyle(ph: Ph, m: Master): CSSProperties {
  const isTitle = ph.type === 'title';
  return {
    left: ph.x, top: ph.y, width: ph.w, height: ph.h, fontSize: ph.size, textAlign: ph.align ?? 'left',
    color: isTitle ? m.titleColor : m.textColor, fontFamily: isTitle ? m.titleFont : m.bodyFont, fontWeight: isTitle ? 800 : 400,
  };
}

/** liên kết hiển thị cho người dùng */
export const hrefLabel = (h: string) => (h.startsWith('slide:') ? `trang chiếu ${h.slice(6)}` : ({ next: 'trang kế tiếp', prev: 'trang trước', first: 'trang đầu', last: 'trang cuối' } as Record<string, string>)[h] ?? h);

export function SlideView(p: {
  s: SlideT; deck: Deck; scale: number; num?: number;
  editable?: boolean; onEdit?: (patch: Partial<SlideT>) => void;
  /** add: giữ Shift/Ctrl khi bấm – thêm/bớt đối tượng khỏi vùng chọn */
  selected?: string | null; onSelect?: (id: string | null, add?: boolean) => void;
  /** nhiều đối tượng đang chọn (gồm cả selected) */
  multiSel?: string[]; onMarquee?: (ids: string[]) => void;
  /** kéo/đổi cỡ/xoay: vị trí mới của một hay nhiều đối tượng (khóa là mã hình hoặc title/body/body2) */
  onBoxes?: (m: Record<string, Partial<Shape>>) => void;
  /** giữ Ctrl khi thả chuột: để lại bản sao ở chỗ cũ */
  onDragCopy?: (from: Shape[]) => void;
  /** bấm vào chỗ giữ chỗ ảnh đang trống */
  onPicPh?: (ph: Ph) => void;
  onShapeDrag?: (id: string, patch: Partial<Shape>) => void;
  animOf?: (target: string) => CSSProperties | undefined;
  badges?: Record<string, number[]>;
  overlay?: ReactNode;
  /** ô bảng: sửa xong một ô; chọn ô; bấm đúp đối tượng (biểu đồ → hộp thoại); hiện cả đối tượng ẩn; nhận xét */
  onCell?: (shapeId: string, r: number, c: number, text: string, rich?: Rich) => void;
  /** vùng ô đang chọn trong bảng (kéo qua nhiều ô, Shift + bấm) */
  cells?: CellRng | null; onCells?: (g: CellRng | null) => void;
  onCellFocus?: (shapeId: string, r: number, c: number) => void;
  onShapeDblClick?: (id: string) => void;
  showHidden?: boolean;
  showComments?: boolean; onCommentClick?: (id: string) => void;
  grid?: boolean; guides?: boolean;
  onShapeClick?: (sh: Shape) => void;
  /** chọn lại tệp cho video/âm thanh bị thiếu */
  onRelink?: (sh: Shape) => void;
  /** bắt đầu/kết thúc kéo chuột (gộp thành một bước Hoàn tác) */
  onGesture?: (on: boolean) => void;
  /** yêu cầu vào chế độ sửa chữ của hình (Enter như PowerPoint, sau khi định dạng chữ đang chọn) */
  editReq?: { id: string; n: number };
  /** đang vẽ đường nối: kéo trên trang từ điểm này tới điểm kia (hoặc bấm một lần), xong thì trả về hình học và chỗ bám */
  drawLine?: Shape | null; onDrawLine?: (geo: Partial<Shape>, dragged: boolean) => void;
  /** trình chiếu: video/âm thanh phát được (bấm vào để phát/tạm dừng) */
  mediaShow?: boolean;
}) {
  const { s, deck, scale } = p;
  const size = sizeOf(deck);
  const layout = deck.layouts.find((l) => l.id === s.layout) ?? deck.layouts[0];
  const m = deck.master;
  const st = (id: string) => p.animOf?.(id);
  const cellPad = `${3.6 * ptPxOf(size)}px ${7.2 * ptPxOf(size)}px`; // lề trong ô mặc định của PowerPoint
  const [editing, setEditing] = useState<string | null>(null);
  useEffect(() => { if (editing && p.selected !== editing) setEditing(null); }, [p.selected, editing]);
  useLayoutEffect(() => { if (p.editReq && p.editable && p.selected === p.editReq.id) setEditing(p.editReq.id); }, [p.editReq?.n]); // eslint-disable-line react-hooks/exhaustive-deps
  const canText = (sh: Shape) => !['table', 'chart', 'image', 'keep', 'line'].includes(sh.kind);
  const multi = p.multiSel && p.multiSel.length > 1 ? p.multiSel : undefined;
  /** kéo chuột: di chuyển (mọi đối tượng đang chọn), đổi cỡ bằng 8 tay nắm, xoay */
  const track = (e: React.MouseEvent, move: (dx: number, dy: number, ev: MouseEvent) => void, end?: (moved: boolean, ev: MouseEvent) => void) => {
    const sx = e.clientX, sy = e.clientY; let moved = false;
    p.onGesture?.(true);
    // mỗi khung hình vẽ một lần và vẽ xong ngay: máy chậm thì lần kéo cuối vẫn nằm trong cùng một bước Hoàn tác
    let last: MouseEvent | null = null, raf = 0;
    const paint = () => { raf = 0; const ev = last; last = null; if (ev) flushSync(() => move((ev.clientX - sx) / scale, (ev.clientY - sy) / scale, ev)); };
    const mv = (ev: MouseEvent) => {
      if (!moved && Math.hypot(ev.clientX - sx, ev.clientY - sy) < 3) return;
      moved = true; last = ev; if (!raf) raf = requestAnimationFrame(paint);
    };
    const up = (ev: MouseEvent) => { cancelAnimationFrame(raf); paint(); window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); end?.(moved, ev); p.onGesture?.(false); };
    window.addEventListener('mousemove', mv);
    window.addEventListener('mouseup', up);
  };
  const put = (id: string, patch: Partial<Shape>) => { if (p.onBoxes) p.onBoxes({ [id]: patch }); else p.onShapeDrag?.(id, patch); };
  const drag = (e: React.MouseEvent, sh: Shape) => {
    if (!p.editable) return;
    if (editing === sh.id) { e.stopPropagation(); return; }
    const add = e.shiftKey || e.ctrlKey || e.metaKey;
    // hộp văn bản đang chọn: bấm lần nữa vào chữ để gõ (như PowerPoint)
    if (sh.kind === 'text' && p.selected === sh.id && !multi && !add && (e.target as Element).closest('.rt, .sl-shape-text')) { e.stopPropagation(); setEditing(sh.id); return; }
    e.stopPropagation();
    e.preventDefault();
    if (e.button !== 0) { if (!multi?.includes(sh.id)) p.onSelect?.(sh.id); return; }
    (document.activeElement as HTMLElement | null)?.blur?.();
    const inMulti = !!multi?.includes(sh.id);
    if (add ? !inMulti && p.selected !== sh.id : !inMulti) p.onSelect?.(sh.id, add);
    const ids = inMulti ? multi! : add && p.selected ? [...new Set([...(multi ?? [p.selected]), sh.id])] : [sh.id];
    const from = ids.flatMap((id) => { const x = s.shapes.find((k) => k.id === id); return x ? [x] : []; });
    const phs = ids.flatMap((id) => { const b = boxOf(id); return b && !from.some((x) => x.id === id) ? [{ id, ...b }] : []; });
    track(e, (dx0, dy0, ev) => {
      let dx = Math.round(dx0), dy = Math.round(dy0);
      if (ev.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) dy = 0; else dx = 0; } // Shift: kéo thẳng ngang/dọc
      p.onBoxes?.(Object.fromEntries([...from, ...phs].map((x) => [x.id, { x: x.x + dx, y: x.y + dy }])));
    }, (moved, ev) => {
      if (moved) { if (ev.ctrlKey || ev.metaKey) p.onDragCopy?.(from); }
      else if (add ? inMulti || p.selected === sh.id : inMulti) p.onSelect?.(sh.id, add); // bấm không kéo: bỏ bớt, hoặc chỉ còn đối tượng này
    });
  };
  /** khung hiện tại của hình hoặc chỗ giữ chỗ */
  const boxOf = (id: string): (Box & { rot?: number }) | undefined => {
    const sh = s.shapes.find((x) => x.id === id); if (sh) return sh;
    const ph = layout.ph.find((x) => x.type === id); return s.phBox?.[id as PhKey] ?? (ph && { x: ph.x, y: ph.y, w: ph.w, h: ph.h });
  };
  const sizeDrag = (e: React.MouseEvent, id: string, hx: number, hy: number) => {
    e.stopPropagation(); e.preventDefault();
    const b = boxOf(id); if (!b) return;
    const sh = s.shapes.find((x) => x.id === id);
    const pic = !!sh && (sh.kind === 'image' || !!sh.media);
    track(e, (dx, dy, ev) => {
      const n = resizeBox(b, hx, hy, dx, dy, pic || ev.shiftKey);
      put(id, sh?.kids ? { ...n, kids: scaleKids(sh, n.w, n.h).kids } : n);
    });
  };
  const rotDrag = (e: React.MouseEvent, sh: Shape) => {
    e.stopPropagation(); e.preventDefault();
    const host = (e.currentTarget as HTMLElement).closest('.slide')!.getBoundingClientRect();
    const cx = host.left + (sh.x + sh.w / 2) * scale, cy = host.top + (sh.y + sh.h / 2) * scale;
    track(e, (_x, _y, ev) => {
      let a = (Math.atan2(ev.clientY - cy, ev.clientX - cx) * 180) / Math.PI + 90;
      a = ev.shiftKey ? Math.round(a / 15) * 15 : Math.round(a);
      put(sh.id, { rot: ((a % 360) + 360) % 360 || undefined });
    });
  };
  /** mép phải từng cột bảng (px) và kéo để đổi độ rộng: hai cột cạnh nhau chia lại, bảng giữ nguyên bề rộng */
  const colsOf = (sh: Shape) => (sh.colW?.length === sh.rows![0].length ? sh.colW : sh.rows![0].map(() => 1 / sh.rows![0].length));
  const colEdges = (sh: Shape) => { let x = 0; return colsOf(sh).map((f) => (x += f * sh.w)); };
  const colDrag = (e: React.MouseEvent, sh: Shape, i: number) => {
    e.stopPropagation(); e.preventDefault(); (document.activeElement as HTMLElement | null)?.blur?.();
    const cw = colsOf(sh), min = 16 / sh.w;
    track(e, (dx) => { const d = Math.max(min - cw[i], Math.min(cw[i + 1] - min, dx / sh.w)); put(sh.id, { colW: cw.map((f, k) => (k === i ? f + d : k === i + 1 ? f - d : f)) }); });
  };
  /** kéo chuột từ ô này sang ô khác: chọn vùng ô; Shift + bấm: nới vùng; bấm phải trong vùng: giữ vùng */
  const cellDown = (e: React.MouseEvent<HTMLElement>, sh: Shape, r: number, c: number) => {
    e.stopPropagation(); if (!p.editable) return;
    const g = p.cells?.id === sh.id ? p.cells : null, inG = !!g && r >= g.r0 && r <= g.r1 && c >= g.c0 && c <= g.c1;
    if (e.button !== 0) { if (inG) e.preventDefault(); else { p.onCells?.(null); p.onSelect?.(sh.id); } return; }
    const pick = (a: [number, number], b: [number, number]) => { (document.activeElement as HTMLElement | null)?.blur?.(); window.getSelection()?.removeAllRanges(); p.onSelect?.(sh.id); p.onCells?.(growRng(sh, { id: sh.id, r0: a[0], c0: a[1], r1: b[0], c1: b[1] })); };
    const act = (document.activeElement as HTMLElement | null)?.closest?.<HTMLElement>(`[data-sh="${sh.id}"] td[data-rc]`)?.dataset.rc?.split(',').map(Number) as [number, number] | undefined;
    if (e.shiftKey && (g || (act && (act[0] !== r || act[1] !== c)))) { e.preventDefault(); pick(g ? [g.r0, g.c0] : act!, [r, c]); return; }
    p.onCells?.(null); p.onSelect?.(sh.id);
    let last = '', on = false;
    const mv = (ev: MouseEvent) => {
      const td = document.elementFromPoint(ev.clientX, ev.clientY)?.closest<HTMLElement>(`[data-sh="${sh.id}"] td[data-rc]`), k = td?.dataset.rc; if (!k) { if (on) ev.preventDefault(); return; }
      if (!on && k === `${r},${c}`) return; ev.preventDefault(); on = true; if (k === last) { if ((document.activeElement as HTMLElement | null)?.isContentEditable) (document.activeElement as HTMLElement).blur(); return; } last = k;
      const q = k.split(',').map(Number); pick([r, c], [q[0], q[1]]);
    };
    const stop = (ev: Event) => { if (on) ev.preventDefault(); }; document.addEventListener('selectstart', stop, true);
    // WebKit (bản Mac) đặt con trỏ vào ô cuối khi đang kéo: thả chuột thì chọn lại đúng vùng ô
    const up = () => { window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); document.removeEventListener('selectstart', stop, true); if (on && last) { const q = last.split(',').map(Number), z = () => pick([r, c], [q[0], q[1]]); z(); setTimeout(() => { if ((document.activeElement as HTMLElement | null)?.closest?.(`[data-sh="${sh.id}"] td`)) z(); }, 0); } };
    window.addEventListener('mousemove', mv); window.addEventListener('mouseup', up);
  };
  /** gõ xong một ô: chữ có định dạng riêng thì đọc lại đủ định dạng từng đoạn chữ */
  const cellBlur = (e: React.FocusEvent<HTMLElement>, sh: Shape, r: number, c: number, cell: string, rich?: Rich) => {
    const td = e.currentTarget, rt = rich && td.querySelector<HTMLElement>('.rt');
    if (rich) {
      const nr = rt ? richFromDom(rt, rich) : richFromPlain(rich, td.innerText.replace(/\n$/, '')); const t = plainOf(nr);
      if (richPrint(nr) !== richPrint(rich)) p.onCell?.(sh.id, r, c, t, nr); else if (rt) dropWait(rt); return;
    }
    const t = td.innerText.replace(/\n$/, ''); if (t !== cell) p.onCell?.(sh.id, r, c, t);
  };
  const HANDLES: [number, number, string][] = [[-1, -1, 'nw'], [0, -1, 'n'], [1, -1, 'ne'], [1, 0, 'e'], [1, 1, 'se'], [0, 1, 's'], [-1, 1, 'sw'], [-1, 0, 'w']];
  const handles = (id: string) => HANDLES.map(([hx, hy, k]) => <i key={k} className={'handle h-' + k} onMouseDown={(e) => sizeDrag(e, id, hx, hy)} />);
  /** khung chọn của chỗ giữ chỗ: kéo viền để dời, kéo tay nắm để đổi cỡ */
  const phFrame = (key: PhKey) => {
    const b = boxOf(key); if (!b) return null;
    return (
      <div key={key + '-fr'} className="ph-frame" style={{ left: b.x, top: b.y, width: b.w, height: b.h }}>
        {['t', 'r', 'b', 'l'].map((k) => <i key={k} className={'ph-edge e-' + k} onMouseDown={(e) => {
          e.stopPropagation(); e.preventDefault(); (document.activeElement as HTMLElement | null)?.blur?.();
          track(e, (dx, dy) => put(key, { x: b.x + Math.round(dx), y: b.y + Math.round(dy) }));
        }} />)}
        {handles(key)}
      </div>
    );
  };
  /* ---------- đường nối: kéo từng đầu, bám điểm nối của hình ---------- */
  const [hot, setHot] = useState<{ sites: Site[]; at: number } | null>(null);
  const [draft, setDraft] = useState<Partial<Shape> | null>(null);
  const phBoxes = (): PhBoxes => Object.fromEntries((['title', 'body', 'body2'] as const).map((k) => [k, boxOf(k)]));
  /** điểm trên trang dưới con trỏ và chỗ bám (giữ Alt: không bám; Shift: đường thẳng theo bậc 45°) */
  const snapAt = (pt: Pt, ev: { altKey: boolean; shiftKey: boolean }, from?: Pt): { pt: Pt; glue?: Glue } => {
    const h = ev.altKey ? null : hotAt(s.shapes, phBoxes(), pt, 12 / scale); setHot(h);
    if (h) return { pt: h.sites[h.at].p, glue: { id: h.id, idx: h.at } };
    if (ev.shiftKey && from) { const d = Math.hypot(pt[0] - from[0], pt[1] - from[1]), a = (Math.round(Math.atan2(pt[1] - from[1], pt[0] - from[0]) / (Math.PI / 4)) * Math.PI) / 4; return { pt: [from[0] + d * Math.cos(a), from[1] + d * Math.sin(a)] }; }
    return { pt };
  };
  const endDrag = (e: React.MouseEvent, sh: Shape, which: 'st' | 'end') => {
    e.stopPropagation(); e.preventDefault(); if (e.button !== 0) return;
    const ends = lineEnds(sh), from = ends[which === 'st' ? 0 : 1], other = ends[which === 'st' ? 1 : 0];
    track(e, (dx, dy, ev) => {
      const n = snapAt([from[0] + dx, from[1] + dy], ev, lineKind(sh) === 'straight' ? other : undefined);
      put(sh.id, withEnd(sh, which, n.pt, n.glue, targets(s.shapes, phBoxes())));
    }, () => setHot(null));
  };
  const bendDrag = (e: React.MouseEvent, sh: Shape) => {
    e.stopPropagation(); e.preventDefault(); const from = bendAt(sh)!;
    track(e, (dx, dy) => put(sh.id, bendTo(sh, [from[0] + dx, from[1] + dy])));
  };
  const lineFrame = (sh: Shape) => {
    const k = 1 / (scale || 1), [a, b] = lineEnds(sh), m = bendAt(sh);
    const dot = (key: string, pt: Pt, cls: string, tip: string, fn: (e: React.MouseEvent) => void) => <i key={key} className={'ln-h ' + cls} title={tip} style={{ left: pt[0], top: pt[1], transform: `translate(-50%, -50%) scale(${k})${cls === 'bend' ? ' rotate(45deg)' : ''}` }} onMouseDown={fn} />;
    return <>
      {dot('a', a, 'st' + (sh.cx?.st ? ' on' : ''), sh.cx?.st ? 'Đầu đường đang dính vào hình. Kéo để đổi chỗ nối' : 'Kéo vào một hình để nối', (e) => endDrag(e, sh, 'st'))}
      {dot('b', b, 'end' + (sh.cx?.end ? ' on' : ''), sh.cx?.end ? 'Cuối đường đang dính vào hình. Kéo để đổi chỗ nối' : 'Kéo vào một hình để nối', (e) => endDrag(e, sh, 'end'))}
      {m && dot('m', m, 'bend', 'Kéo để dời chỗ gấp', (e) => bendDrag(e, sh))}
    </>;
  };
  const pagePt = (e: { clientX: number; clientY: number }, el: Element): Pt => { const r = el.getBoundingClientRect(); return [(e.clientX - r.left) / scale, (e.clientY - r.top) / scale]; };
  const drawStart = (e: React.MouseEvent) => {
    e.stopPropagation(); e.preventDefault(); if (e.button !== 0 || !p.drawLine) return;
    const base = p.drawLine; const s0 = snapAt(pagePt(e, e.currentTarget), e), T = targets(s.shapes, phBoxes());
    const sh: Shape = { ...base, x: s0.pt[0], y: s0.pt[1], w: 0, h: 0, cx: s0.glue ? { st: s0.glue } : undefined };
    let geo: Partial<Shape> | null = null; const host = e.currentTarget;
    track(e, (dx, dy, ev) => { const a = pagePt(e, host); const n = snapAt([a[0] + dx, a[1] + dy], ev, lineKind(base) === 'straight' ? s0.pt : undefined); geo = withEnd(sh, 'end', n.pt, n.glue, T); setDraft({ ...sh, ...geo }); },
      (moved) => { setHot(null); setDraft(null); p.onDrawLine?.(moved && geo ? geo : { x: s0.pt[0] - base.w / 2, y: s0.pt[1] - base.h / 2 }, moved); });
  };
  const lineLayer = p.editable && (
    <>
      {draft && <div className="sl-shape line" style={{ left: draft.x, top: draft.y, width: draft.w, height: draft.h, transform: draft.rot ? `rotate(${draft.rot}deg)` : undefined }}><GeomSvg sh={draft as Shape} /></div>}
      {hot?.sites.map((q, i) => <i key={i} className={'ln-site' + (i === hot.at ? ' at' : '')} style={{ left: q.p[0], top: q.p[1], transform: `translate(-50%, -50%) scale(${1 / (scale || 1)})` }} />)}
      {p.drawLine && <div className="ln-draw" onMouseDown={drawStart} onMouseMove={(e) => { if (!e.buttons) snapAt(pagePt(e, e.currentTarget), e); }} onMouseLeave={(e) => { if (!e.buttons) setHot(null); }} />}
    </>
  );
  /** kéo chuột trên nền trang: khoanh vùng chọn nhiều đối tượng */
  const [rubber, setRubber] = useState<Box | null>(null);
  const marquee = (e: React.MouseEvent) => {
    p.onSelect?.(null);
    if (!p.editable || !p.onMarquee || e.button !== 0) return;
    const host = e.currentTarget.getBoundingClientRect(); const x0 = (e.clientX - host.left) / scale, y0 = (e.clientY - host.top) / scale;
    let r: Box | null = null;
    const mv = (ev: MouseEvent) => { const x = (ev.clientX - host.left) / scale, y = (ev.clientY - host.top) / scale; r = { x: Math.min(x, x0), y: Math.min(y, y0), w: Math.abs(x - x0), h: Math.abs(y - y0) }; if (r.w > 4 || r.h > 4) setRubber(r); };
    const up = () => {
      window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); setRubber(null);
      if (!r || (r.w <= 4 && r.h <= 4)) return;
      const b = r, inside = (k: Box) => k.x >= b.x && k.y >= b.y && k.x + k.w <= b.x + b.w && k.y + k.h <= b.y + b.h;
      const ids = [...layout.ph.filter((k) => k.type !== 'pic').map((k) => k.type as string), ...s.shapes.filter((k) => !k.hidden).map((k) => k.id)].filter((id) => { const k = boxOf(id); return k && inside(outerBox(k)); });
      p.onMarquee!(ids);
    };
    window.addEventListener('mousemove', mv); window.addEventListener('mouseup', up);
  };
  const badge = (id: string) => p.badges?.[id]?.length ? <span className="fx-badge">{p.badges[id].join(',')}</span> : null;
  /** thứ tự lớp gốc: chỗ giữ chỗ nằm ngay sau hình nào */
  const phAfter = (k: string) => { const a = s.phAfter?.[k as PhKey]; return a && s.shapes.some((x) => x.id === a && (!x.hidden || p.showHidden)) ? a : ''; };
  const focusEnd = (box: HTMLElement) => {
    const el = box.querySelector<HTMLElement>('.rt'); if (!el) return;
    el.focus(); const sel = window.getSelection(); if (sel) { const rg = document.createRange(); rg.selectNodeContents(el); rg.collapse(false); sel.removeAllRanges(); sel.addRange(rg); }
  };
  /** lời nhắc ở chỗ giữ chỗ còn trống – chỉ hiện khi soạn, không trình chiếu, không in */
  const prompt = (key: PhKey, val: string) => (p.editable && !val.trim() ? t18(key === 'title' ? 'Bấm để thêm tiêu đề' : key === 'body' && layout.kind === 'title' ? 'Bấm để thêm phụ đề' : 'Bấm để thêm nội dung') : undefined);
  const text = (ph: Ph) => {
    const key = ph.type as 'title' | 'body' | 'body2';
    const val = s[key];
    const rich = phRichOf(s, key, layout);
    if (rich) {
      const box = s.phBox?.[key] ?? ph;
      const perParaR = key !== 'title' && rich.paras.some((_, i) => p.animOf?.(`${key}#${i}`));
      return (
        <div key={s.id + key} data-ph={key} data-prompt={prompt(key, val)} className={'sl-ph rich' + (p.selected === key || multi?.includes(key) ? ' sel' : '')} style={{ left: box.x, top: box.y, width: box.w, height: box.h, ...st(key) }}
          onMouseDown={(e) => { if (!p.editable) return; e.stopPropagation(); p.onSelect?.(key); if (!(e.target as Element).closest('.rt')) { e.preventDefault(); focusEnd(e.currentTarget); } }}>
          <RichText r={rich} editable={p.editable && !perParaR} onFocus={() => p.onSelect?.(key)} paraStyle={perParaR ? (i) => st(`${key}#${i}`) : undefined}
            onDone={(nr) => p.onEdit?.({ [key]: plainOf(nr), phRich: { ...s.phRich, [key]: nr } } as Partial<SlideT>)} />
          {badge(key)}
        </div>
      );
    }
    const lines = val.split('\n');
    const perPara = ph.type !== 'title' && lines.some((_, i) => p.animOf?.(`${key}#${i}`));
    return (
      <div
        key={s.id + key + '|' + val}
        data-ph={key}
        data-prompt={prompt(key, val)}
        className={'sl-ph' + (p.selected === key || multi?.includes(key) ? ' sel' : '')}
        style={{ ...phStyle({ ...ph, ...s.phBox?.[key] }, m), ...st(key) }}
        contentEditable={p.editable && !perPara}
        suppressContentEditableWarning
        onFocus={() => p.onSelect?.(key)}
        onMouseDown={(e) => { if (p.editable) { e.stopPropagation(); p.onSelect?.(key); } }}
        onBlur={(e) => { const el = e.currentTarget; const b = el.querySelector<HTMLElement>('.fx-badge'); if (b) b.style.display = 'none'; const t = el.innerText.replace(/\n$/, ''); if (b) b.style.display = ''; if (t !== val) p.onEdit?.({ [key]: t } as Partial<SlideT>); }}
      >
        {perPara ? lines.map((l, i) => <div key={i} style={st(`${key}#${i}`)}>{l || ' '}</div>) : raw(val)}
        {badge(key)}
      </div>
    );
  };
  /** đã có ảnh nằm ở chỗ giữ chỗ ảnh */
  const picFilled = (ph: Ph) => s.shapes.some((x) => x.kind === 'image' && x.x < ph.x + ph.w * 0.8 && x.x + x.w > ph.x + ph.w * 0.2 && x.y < ph.y + ph.h * 0.8 && x.y + x.h > ph.y + ph.h * 0.2);
  const selPh = p.editable && !multi && ['title', 'body', 'body2'].includes(p.selected ?? '') ? (p.selected as PhKey) : null;
  return (
    <div className="slide-box" style={{ width: size.w * scale, height: size.h * scale }}>
      <div className="slide" style={{ transform: `scale(${scale})`, width: size.w, height: size.h, background: s.bgCss ?? layout.bgCss ?? m.bgCss ?? m.bg, color: m.textColor, '--ptpx': ptPxOf(size) } as CSSProperties} onMouseDown={marquee}>
        {layout.deco?.map((sh) => (
          <div key={sh.id} className="sl-deco" style={{ left: sh.x, top: sh.y, width: sh.w, height: sh.h, transform: sh.rot ? `rotate(${sh.rot}deg)` : undefined }}><ShapeBody sh={sh} /></div>
        ))}
        <MasterDecor deck={deck} layout={layout} num={p.num} slideIsTitle={layout.kind === 'title'} />
        {layout.ph.map((ph) => (ph.type === 'pic'
          ? p.editable && !picFilled(ph) && <button key="pic" className="sl-pic" style={{ left: ph.x, top: ph.y, width: ph.w, height: ph.h }} onMouseDown={(e) => e.stopPropagation()} onClick={() => p.onPicPh?.(ph)}><ImageIcon size={48} /><span>Bấm để thêm ảnh</span></button>
          : !phAfter(ph.type) && text(ph)))}
        {(['title', 'body', 'body2'] as const).filter((k) => s.phBox?.[k] && !layout.ph.some((ph) => ph.type === k) && !phAfter(k)).map((k) => text({ type: k, ...s.phBox![k]!, size: 18 }))}
        {s.shapes.filter((sh) => !sh.hidden || p.showHidden).flatMap((sh) => [(
          <div key={sh.id} data-sh={sh.id} className={'sl-shape' + (p.selected === sh.id || multi?.includes(sh.id) ? ' sel' : '') + (sh.kind === 'keep' ? ' keep' : '') + (sh.kind === 'table' ? ' tbl' : '') + (isConn(sh) ? ' line' : '') + (sh.hidden ? ' ghost' : '')} title={sh.kind === 'keep' && !sh.kids ? `${sh.label ?? 'Đối tượng'} – P.Office chưa chỉnh sửa được, giữ nguyên khi lưu` : sh.href ? 'Liên kết: ' + hrefLabel(sh.href) : undefined} style={{ left: sh.x, top: sh.y, width: sh.w, height: sh.h, rotate: sh.rot ? `${sh.rot}deg` : undefined, ...st(sh.id) }} data-edit={editing === sh.id ? '1' : undefined} onMouseDown={(e) => drag(e, sh)} onDoubleClick={() => { if (p.editable && canText(sh)) setEditing(sh.id); p.onShapeDblClick?.(sh.id); }} onClick={(e) => { if (p.onShapeClick && sh.href) { e.stopPropagation(); p.onShapeClick(sh); } }}>
            {sh.kind === 'table' && sh.rows ? (
              <>
                {p.editable && p.selected === sh.id && <i className="sl-move" title="Kéo để di chuyển bảng" />}
                {p.editable && p.selected === sh.id && !multi && colEdges(sh).slice(0, -1).map((x, i) => <i key={i} className="tcol-h" style={{ left: x }} title="Kéo để đổi độ rộng cột" onMouseDown={(e) => colDrag(e, sh, i)} />)}
                <table className={'sl-tbl' + (p.editable && p.cells?.id === sh.id ? ' picking' : '')} style={{ width: sh.w, height: sh.h, borderColor: sh.stroke, fontFamily: sh.font ?? m.bodyFont, fontSize: sh.textSize ? sh.textSize * ptPxOf(size) : 18, color: sh.textColor ?? m.textColor, fontWeight: sh.bold ? 700 : undefined, fontStyle: sh.italic ? 'italic' : undefined }}>
                  <colgroup>{(sh.colW ?? sh.rows[0].map(() => 1 / sh.rows![0].length)).map((f, i) => <col key={i} style={{ width: `${f * 100}%` }} />)}</colgroup>
                  <tbody>
                    {sh.rows.map((row, ri) => (
                      <tr key={ri} className={ri === 0 && sh.hdr ? 'hdr' : ''} style={{ ...(ri === 0 && sh.hdr && (!sh.cellFmt || sh.over) ? { background: sh.fill, color: '#fff' } : (!sh.cellFmt || sh.over) && sh.band !== false && (ri > 0 || !sh.hdr) ? { background: tint(sh.fill, (ri - (sh.hdr ? 1 : 0)) % 2 === 0 ? 0.6 : 0.8) } : {}), ...(sh.rowH?.length === sh.rows!.length ? { height: sh.rowH[ri] } : {}) }}>
                        {row.map((cell, ci) => {
                          // bảng đọc từ PowerPoint: tô/viền/chữ từng ô như tệp gốc; ô đã sửa chữ thì hiện chữ thường theo định dạng chữ đầu ô
                          const cf = sh.cellFmt?.[ri]?.[ci];
                          if (covered(sh, ri, ci)) return null;
                          const sp = sh.span?.[ri]?.[ci] || undefined;
                          const bdr = `1px solid ${sh.stroke}`, rich = ownRich(sh, ri, ci), g = p.editable && p.cells?.id === sh.id ? p.cells : null;
                          const cs: CSSProperties = cf ? { background: cf.fill,  verticalAlign: cf.anchor === 'ctr' ? 'middle' : cf.anchor === 'b' ? 'bottom' : !cf.anchor && sh.over ? undefined : 'top', padding: cf.mar ? `${cf.mar[1]}px ${cf.mar[2]}px ${cf.mar[3]}px ${cf.mar[0]}px` : cellPad } : {};
                          return (
                          <td key={ci} colSpan={cf?.span?.[0] ?? sp?.[0]} rowSpan={cf?.span?.[1] ?? sp?.[1]} data-rc={`${ri},${ci}`} className={((cf && (!sh.over || rich)) ? 'fmt' : '') + (g && ri >= g.r0 && ri <= g.r1 && ci >= g.c0 && ci <= g.c1 ? ' csel' : '') || undefined} style={{ borderTop: cf?.bd?.[0] ?? bdr, borderRight: cf?.bd?.[1] ?? bdr, borderBottom: cf?.bd?.[2] ?? bdr, borderLeft: cf?.bd?.[3] ?? bdr, padding: cellPad, ...cs }} contentEditable={p.editable} suppressContentEditableWarning
                            onMouseDown={(e) => cellDown(e, sh, ri, ci)} onFocus={() => p.onCellFocus?.(sh.id, ri, ci)}
                            onBlur={(e) => cellBlur(e, sh, ri, ci, cell, rich)}>{rich ? <RichText r={rich} /> : raw(cell)}</td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </>
            ) : sh.kind === 'chart' && sh.chart ? (
              <div className="sl-chart" dangerouslySetInnerHTML={{ __html: chartSvg({ ...sh.chart, w: sh.w, h: sh.h }, chartTheme(m)) }} />
            ) : sh.media && p.mediaShow ? <MediaEl sh={sh} scope="show" scale={scale} slide={size} />
              : sh.kids ? <ShapeBody sh={sh} /> : isFileGeom(sh) ? <GeomSvg sh={sh} hit={p.editable || p.onShapeClick ? 12 / (scale || 1) : undefined} /> : <ShapeSvg sh={sh} selected={p.selected === sh.id} />}
            {sh.media && p.editable && <MediaEl sh={sh} scope="edit" selected={p.selected === sh.id} scale={scale} slide={size} />}
            {sh.kind === 'text' && isFileGeom(sh) && p.selected === sh.id && <i className="sl-txt-sel" />}
            {sh.lost && p.editable && <button className="sl-lost" style={{ transform: `scale(${1 / (p.scale || 1)})` }} onMouseDown={(e) => e.stopPropagation()} onClick={() => p.onRelink?.(sh)}>Không tìm thấy {sh.lost.type === 'video' ? 'video' : 'âm thanh'}{sh.lost.file ? ` “${sh.lost.file}”` : ''}. Bấm để chọn lại tệp</button>}
            {sh.href && p.editable && <span className="sl-link"><Link2 size={12} /></span>}
            {!sh.kids && (() => {
              const r = shapeRichOf(sh);
              const ed = editing === sh.id;
              if (r && (sh.text || ed)) return <RichText r={r} editable={ed} autoFocus={ed} onDone={(nr) => p.onShapeDrag?.(sh.id, { rich: nr, text: plainOf(nr) || undefined })} onExit={() => setEditing(null)} />;
              if (sh.text || (ed && canText(sh))) return (
                <span key={sh.text ?? ''} className={'sl-shape-text' + (sh.kind === 'text' ? ' free' : '') + (ed ? ' editing' : '')} style={shapeTextStyle(sh)} contentEditable={ed} suppressContentEditableWarning
                  ref={(el) => { if (el && ed && document.activeElement !== el) { el.focus(); const sel = window.getSelection(); if (sel) { const rg = document.createRange(); rg.selectNodeContents(el); rg.collapse(false); sel.removeAllRanges(); sel.addRange(rg); } } }}
                  onBlur={(e) => { if (!ed) return; const t = e.currentTarget.innerText.replace(/\n$/, ''); if (t !== (sh.text ?? '')) p.onShapeDrag?.(sh.id, { text: t || undefined }); setEditing(null); }}>{raw(sh.text)}</span>
              );
              return null;
            })()}
            {sh.kind === 'keep' && !sh.kids && <span className="sl-shape-text keep-label">{sh.label ?? 'Đối tượng'}</span>}
            {badge(sh.id)}
            {p.editable && p.selected === sh.id && !multi && editing !== sh.id && !isConn(sh) && <>{handles(sh.id)}{sh.kind !== 'table' && sh.kind !== 'chart' && <i className="rot-h" title="Kéo để xoay (giữ Shift: từng 15°)" onMouseDown={(e) => rotDrag(e, sh)} />}</>}
          </div>
        ), ...(['title', 'body', 'body2'] as const).filter((k) => phAfter(k) === sh.id).map((k) => { const ph = layout.ph.find((x) => x.type === k) ?? (s.phBox?.[k] ? { type: k, ...s.phBox[k]!, size: 18 } : undefined); return ph ? text(ph) : null; })])}
        {selPh && phFrame(selPh)}
        {p.editable && !multi && (() => { const sh = s.shapes.find((x) => x.id === p.selected); return sh && isConn(sh) && !sh.hidden ? lineFrame(sh) : null; })()}
        {p.editable && multi && (() => { const b = unionBox(multi.flatMap((id) => { const k = boxOf(id); return k ? [outerBox(k)] : []; })); return Number.isFinite(b.x) ? <div className="multi-frame" style={{ left: b.x, top: b.y, width: b.w, height: b.h }} /> : null; })()}
        {rubber && <div className="rubber" style={{ left: rubber.x, top: rubber.y, width: rubber.w, height: rubber.h }} />}
        {s.ink && s.ink.length > 0 && <InkLayer strokes={s.ink} size={size} />}
        {p.grid && <div className="sl-grid" />}
        {p.guides && <><div className="sl-guide v" style={{ left: size.w / 2 }} /><div className="sl-guide h" style={{ top: size.h / 2 }} /></>}
        {p.showComments && s.comments?.map((cm, i) => <button key={cm.id} className="sl-cmt" style={{ left: cm.x, top: cm.y }} title={rawA(`${cm.author}: ${cm.text}`)} onMouseDown={(e) => e.stopPropagation()} onClick={() => p.onCommentClick?.(cm.id)}><MessageSquare size={12} /> {i + 1}</button>)}
        {lineLayer}
        {p.overlay}
      </div>
    </div>
  );
}
