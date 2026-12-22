import { useEffect, useId, useRef, useState, type CSSProperties, type ReactNode } from 'react';
import { ImageIcon } from 'lucide-react';
import type { HF, Layout, Master, Ph, Rich, Shape, SlideSize, SlideT, Stroke } from './model';
import { fillColor, prstPath, type Fill, type Line } from './dml';
import { bulletTexts, paraCss, plainOf, richFromDom, richFromPlain, richPrint, runCss } from './rich';
import { DEFAULT_SIZE, today } from './model';
import { chartSvg } from '../writer/chart';
import { Link2, MessageSquare } from 'lucide-react';
import { MediaEl } from './media-ui';

export type Deck = { master: Master; layouts: Layout[]; hf: HF; size?: SlideSize };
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
  useEffect(() => {
    if (!autoFocus || !ref.current) return;
    const el = ref.current; el.focus();
    const sel = window.getSelection(); if (sel) { const rg = document.createRange(); rg.selectNodeContents(el); rg.collapse(false); sel.removeAllRanges(); sel.addRange(rg); }
  }, [autoFocus]);
  const bus = bulletTexts(r);
  const [l, t, rr, b] = r.ins;
  const vert = r.vert && r.vert !== 'horz';
  return (
    <div className="rt-box" style={{ justifyContent: r.anchor === 'ctr' ? 'center' : r.anchor === 'b' ? 'flex-end' : 'flex-start', padding: `${t}px ${rr}px ${b}px ${l}px`, writingMode: vert ? 'vertical-rl' : undefined, transform: r.vert === 'vert270' ? 'rotate(180deg)' : undefined }}>
      <div key={richPrint(r)} ref={ref} className={'rt' + (r.wrap ? '' : ' nowrap')} data-k={(r.scale ?? 1) * r.ptPx} contentEditable={editable} suppressContentEditableWarning
        onFocus={onFocus}
        onBlur={(e) => { if (onDone) { const nr = richFromDom(e.currentTarget, r); if (richPrint(nr) !== richPrint(r)) onDone(nr); } onExit?.(); }}>
        {r.paras.map((p, i) => {
          const text = p.runs.some((x) => x.t || x.br);
          return (
            <div key={i} data-pi={i} className="rt-p" data-bu={bus[i] ?? undefined} data-bi={bus[i] && p.indent >= 0 ? '1' : undefined} style={{ ...paraCss(r, p, i === 0, bus[i]), ...paraStyle?.(i) }}>
              {text ? p.runs.map((x, j) => (x.br ? <br key={j} /> : <span key={j} data-ri={j} style={runCss(r, x)}>{x.t}</span>)) : <br />}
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
const ORIG_ROWS = new WeakMap<Shape, string[][] | null>();
const origRows = (sh: Shape): string[][] | null => { if (!ORIG_ROWS.has(sh)) { let r: string[][] | null = null; try { r = sh.orig ? (JSON.parse(sh.orig).rows ?? null) : null; } catch { r = null; } ORIG_ROWS.set(sh, r); } return ORIG_ROWS.get(sh)!; };
/** tô/viền đang dùng: giữ kiểu gốc (chuyển sắc, ảnh, nét đứt…) khi người dùng chưa đổi màu */
const effFill = (sh: Shape): Fill | undefined => (sh.fillX && fillColor(sh.fillX) === sh.fill ? sh.fillX : !sh.fill || sh.fill === 'transparent' ? undefined : { kind: 'solid', c: sh.fill });
const effLine = (sh: Shape): Line | null => (sh.lineX !== undefined && (sh.lineX ? sh.lineX.c : 'transparent') === sh.stroke ? sh.lineX : sh.stroke && sh.stroke !== 'transparent' ? { c: sh.stroke, w: sh.lineX?.w ?? 2 } : null);
/** hình đọc từ PowerPoint (hình dạng có sẵn, hình tự vẽ, ảnh cắt, đường có mũi tên) */
export const isFileGeom = (sh: Shape) => sh.fillX !== undefined || sh.lineX !== undefined || !!sh.kids;
function Marker({ id, type, c }: { id: string; type: string; c: string }) {
  const d = type === 'oval' ? undefined : type === 'diamond' ? 'M0,5 L5,0 L10,5 L5,10 Z' : type === 'stealth' ? 'M0,0 L10,5 L0,10 L3,5 Z' : type === 'arrow' ? 'M0,0 L10,5 L0,10' : 'M0,0 L10,5 L0,10 Z';
  return (
    <marker id={id} viewBox="0 0 10 10" refX={type === 'oval' || type === 'diamond' ? 5 : 9} refY="5" markerWidth="3.2" markerHeight="3.2" orient="auto-start-reverse" markerUnits="strokeWidth">
      {d ? <path d={d} fill={type === 'arrow' ? 'none' : c} stroke={type === 'arrow' ? c : 'none'} strokeWidth={type === 'arrow' ? 1.6 : 0} /> : <circle cx="5" cy="5" r="4.5" fill={c} />}
    </marker>
  );
}
export function GeomSvg({ sh }: { sh: Shape }) {
  const gid = 'g' + useId().replace(/[^a-zA-Z0-9]/g, '');
  const w = Math.max(1, sh.w), h = Math.max(1, sh.h);
  const line = effLine(sh);
  const flip = sh.flipH || sh.flipV ? `scale(${sh.flipH ? -1 : 1}, ${sh.flipV ? -1 : 1})` : undefined;
  const svgStyle: CSSProperties = { overflow: 'visible', transform: flip, filter: sh.shadow };
  const geo = sh.path ? { d: sh.path, open: false as boolean | undefined, inner: undefined as string | undefined } : prstPath(sh.prst ?? 'rect', w, h, sh.adj);
  const pathT = sh.path ? `scale(${w / 1000} ${h / 1000})` : undefined;
  const strokeProps = line ? { stroke: line.c, strokeWidth: line.w, strokeDasharray: line.dash, strokeLinecap: line.cap ?? 'butt', strokeLinejoin: 'round' as const, vectorEffect: sh.path ? 'non-scaling-stroke' as const : undefined } : { stroke: 'none' };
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
  return (
    <svg width="100%" height="100%" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" style={svgStyle}>
      <defs>{def}{line?.head && <Marker id={gid + 'h'} type={line.head} c={line.c} />}{line?.tail && <Marker id={gid + 't'} type={line.tail} c={line.c} />}</defs>
      <path d={geo.d} transform={pathT} fill={fillAttr} {...strokeProps} markerStart={line?.head ? `url(#${gid}h)` : undefined} markerEnd={line?.tail ? `url(#${gid}t)` : undefined} />
      {geo.inner && <path d={geo.inner} fill="none" {...(line ? strokeProps : { stroke: 'rgba(0,0,0,.35)', strokeWidth: 1 })} />}
    </svg>
  );
}
/** nội dung một đối tượng trong khung của nó: hình + chữ (dùng cho hình trang trí, hình trong nhóm) */
export function ShapeBody({ sh }: { sh: Shape }) {
  const r = shapeRichOf(sh);
  return (
    <>
      {sh.kids ? sh.kids.map((k) => (
        <div key={k.id} className="sl-kid" style={{ left: k.x, top: k.y, width: k.w, height: k.h, transform: k.rot ? `rotate(${k.rot}deg)` : undefined }}><ShapeBody sh={k} /></div>
      )) : isFileGeom(sh) ? <GeomSvg sh={sh} /> : <ShapeSvg sh={sh} />}
      {r && sh.text ? <RichText r={r} /> : sh.text && !sh.kids ? <span className={'sl-shape-text' + (sh.kind === 'text' ? ' free' : '')} style={shapeTextStyle(sh)}>{sh.text}</span> : null}
    </>
  );
}

export function ShapeSvg({ sh, selected }: { sh: Shape; selected?: boolean }) {
  return (
    <svg width="100%" height="100%" viewBox={`0 0 ${sh.w} ${sh.h}`} preserveAspectRatio="none">
      {sh.kind === 'rect' && <rect x="2" y="2" width={sh.w - 4} height={sh.h - 4} rx="6" fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'text' && <rect x="1" y="1" width={sh.w - 2} height={sh.h - 2} fill="transparent" stroke={selected ? '#94a3b8' : 'transparent'} strokeDasharray="4" />}
      {sh.kind === 'ellipse' && <ellipse cx={sh.w / 2} cy={sh.h / 2} rx={sh.w / 2 - 2} ry={sh.h / 2 - 2} fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'triangle' && <polygon points={`${sh.w / 2},3 ${sh.w - 3},${sh.h - 3} 3,${sh.h - 3}`} fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'arrow' && <polygon points={`2,${sh.h * 0.3} ${sh.w * 0.65},${sh.h * 0.3} ${sh.w * 0.65},2 ${sh.w - 2},${sh.h / 2} ${sh.w * 0.65},${sh.h - 2} ${sh.w * 0.65},${sh.h * 0.7} 2,${sh.h * 0.7}`} fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'star' && <polygon points={Array.from({ length: 10 }, (_, i) => { const r = i % 2 ? 0.4 : 1; const a = (Math.PI / 5) * i - Math.PI / 2; return `${sh.w / 2 + Math.cos(a) * r * (sh.w / 2 - 3)},${sh.h / 2 + Math.sin(a) * r * (sh.h / 2 - 3)}`; }).join(' ')} fill={sh.fill} stroke={sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'line' && <line x1="0" y1={sh.h / 2} x2={sh.w} y2={sh.h / 2} stroke={sh.stroke === 'transparent' ? '#334155' : sh.stroke} strokeWidth="2.5" />}
      {sh.kind === 'image' && (sh.src ? <image href={sh.src} width={sh.w} height={sh.h} preserveAspectRatio="none" /> : <rect width={sh.w} height={sh.h} fill="#e2e8f0" />)}
      {sh.kind === 'keep' && <rect x="1" y="1" width={sh.w - 2} height={sh.h - 2} fill="rgba(241,245,249,.7)" stroke="#94a3b8" strokeDasharray="6 4" />}
    </svg>
  );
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
          {h.date && <div className="sl-foot l" style={foot}>{h.dateAuto ? today() : h.dateFixed}</div>}
          {h.footer && <div className="sl-foot c" style={foot}>{h.footerText}</div>}
          {h.num && <div className="sl-foot r" style={foot}>{num ?? '‹#›'}</div>}
        </>
      )}
    </>
  );
}

/** Kiểu chữ trong hình khối (đọc từ tệp hoặc mặc định) */
export function shapeTextStyle(sh: Shape): CSSProperties {
  return {
    color: sh.textColor, fontSize: sh.textSize ? sh.textSize * (96 / 72) : undefined, fontFamily: sh.font, fontWeight: sh.bold ? 700 : undefined, fontStyle: sh.italic ? 'italic' : undefined,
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

export function SlideView(p: {
  s: SlideT; deck: Deck; scale: number; num?: number;
  editable?: boolean; onEdit?: (patch: Partial<SlideT>) => void;
  selected?: string | null; onSelect?: (id: string | null) => void;
  onShapeDrag?: (id: string, patch: Partial<Shape>) => void;
  animOf?: (target: string) => CSSProperties | undefined;
  badges?: Record<string, number[]>;
  overlay?: ReactNode;
  /** ô bảng: sửa xong một ô; chọn ô; bấm đúp đối tượng (biểu đồ → hộp thoại); hiện cả đối tượng ẩn; nhận xét */
  onCell?: (shapeId: string, r: number, c: number, text: string) => void;
  onCellFocus?: (shapeId: string, r: number, c: number) => void;
  onShapeDblClick?: (id: string) => void;
  showHidden?: boolean;
  showComments?: boolean; onCommentClick?: (id: string) => void;
  grid?: boolean; guides?: boolean;
  onShapeClick?: (sh: Shape) => void;
  /** bắt đầu/kết thúc kéo chuột (gộp thành một bước Hoàn tác) */
  onGesture?: (on: boolean) => void;
  /** yêu cầu vào chế độ sửa chữ của hình (Enter như PowerPoint, sau khi định dạng chữ đang chọn) */
  editReq?: { id: string; n: number };
  /** trình chiếu: video/âm thanh phát được (bấm vào để phát/tạm dừng) */
  mediaShow?: boolean;
}) {
  const { s, deck, scale } = p;
  const size = sizeOf(deck);
  const layout = deck.layouts.find((l) => l.id === s.layout) ?? deck.layouts[0];
  const m = deck.master;
  const st = (id: string) => p.animOf?.(id);
  const [editing, setEditing] = useState<string | null>(null);
  useEffect(() => { if (editing && p.selected !== editing) setEditing(null); }, [p.selected, editing]);
  useEffect(() => { if (p.editReq && p.editable && p.selected === p.editReq.id) setEditing(p.editReq.id); }, [p.editReq?.n]); // eslint-disable-line react-hooks/exhaustive-deps
  const canText = (sh: Shape) => !['table', 'chart', 'image', 'keep', 'line'].includes(sh.kind);
  const drag = (e: React.MouseEvent, sh: Shape, mode: 'move' | 'size') => {
    if (!p.editable) return;
    if (mode === 'move' && editing === sh.id) { e.stopPropagation(); return; }
    // hộp văn bản đang chọn: bấm lần nữa vào chữ để gõ (như PowerPoint)
    if (mode === 'move' && sh.kind === 'text' && p.selected === sh.id && (e.target as Element).closest('.rt, .sl-shape-text')) { e.stopPropagation(); setEditing(sh.id); return; }
    e.stopPropagation();
    e.preventDefault();
    p.onSelect?.(sh.id);
    const sx = e.clientX, sy = e.clientY;
    p.onGesture?.(true);
    const mv = (ev: MouseEvent) => {
      const dx = (ev.clientX - sx) / scale, dy = (ev.clientY - sy) / scale;
      p.onShapeDrag?.(sh.id, mode === 'move' ? { x: Math.round(sh.x + dx), y: Math.round(sh.y + dy) } : { w: Math.max(20, Math.round(sh.w + dx)), h: Math.max(20, Math.round(sh.h + dy)) });
    };
    const up = () => { window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); p.onGesture?.(false); };
    window.addEventListener('mousemove', mv);
    window.addEventListener('mouseup', up);
  };
  const badge = (id: string) => p.badges?.[id]?.length ? <span className="fx-badge">{p.badges[id].join(',')}</span> : null;
  /** thứ tự lớp gốc: chỗ giữ chỗ nằm ngay sau hình nào */
  const phAfter = (k: string) => { const a = s.phAfter?.[k as PhKey]; return a && s.shapes.some((x) => x.id === a && (!x.hidden || p.showHidden)) ? a : ''; };
  const focusEnd = (box: HTMLElement) => {
    const el = box.querySelector<HTMLElement>('.rt'); if (!el) return;
    el.focus(); const sel = window.getSelection(); if (sel) { const rg = document.createRange(); rg.selectNodeContents(el); rg.collapse(false); sel.removeAllRanges(); sel.addRange(rg); }
  };
  const text = (ph: Ph) => {
    const key = ph.type as 'title' | 'body' | 'body2';
    const val = s[key];
    const rich = phRichOf(s, key, layout);
    if (rich) {
      const box = s.phBox?.[key] ?? ph;
      const perParaR = key !== 'title' && rich.paras.some((_, i) => p.animOf?.(`${key}#${i}`));
      return (
        <div key={s.id + key} data-ph={key} className={'sl-ph rich' + (p.selected === key ? ' sel' : '')} style={{ left: box.x, top: box.y, width: box.w, height: box.h, ...st(key) }}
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
        key={s.id + key}
        data-ph={key}
        className={'sl-ph' + (p.selected === key ? ' sel' : '')}
        style={{ ...phStyle(ph, m), ...st(key) }}
        contentEditable={p.editable && !perPara}
        suppressContentEditableWarning
        onFocus={() => p.onSelect?.(key)}
        onMouseDown={(e) => { if (p.editable) { e.stopPropagation(); p.onSelect?.(key); } }}
        onBlur={(e) => { const el = e.currentTarget; const b = el.querySelector<HTMLElement>('.fx-badge'); if (b) b.style.display = 'none'; const t = el.innerText.replace(/\n$/, ''); if (b) b.style.display = ''; if (t !== val) p.onEdit?.({ [key]: t } as Partial<SlideT>); }}
      >
        {perPara ? lines.map((l, i) => <div key={i} style={st(`${key}#${i}`)}>{l || ' '}</div>) : val}
        {badge(key)}
      </div>
    );
  };
  return (
    <div className="slide-box" style={{ width: size.w * scale, height: size.h * scale }}>
      <div className="slide" style={{ transform: `scale(${scale})`, width: size.w, height: size.h, background: s.bgCss ?? layout.bgCss ?? m.bg, color: m.textColor }} onMouseDown={() => p.onSelect?.(null)}>
        {layout.deco?.map((sh) => (
          <div key={sh.id} className="sl-deco" style={{ left: sh.x, top: sh.y, width: sh.w, height: sh.h, transform: sh.rot ? `rotate(${sh.rot}deg)` : undefined }}><ShapeBody sh={sh} /></div>
        ))}
        <MasterDecor deck={deck} layout={layout} num={p.num} slideIsTitle={layout.kind === 'title'} />
        {layout.ph.map((ph) => (ph.type === 'pic'
          ? <div key="pic" className="sl-pic" style={{ left: ph.x, top: ph.y, width: ph.w, height: ph.h }}><ImageIcon size={48} /><span>Ảnh</span></div>
          : !phAfter(ph.type) && text(ph)))}
        {(['title', 'body', 'body2'] as const).filter((k) => s.phBox?.[k] && !layout.ph.some((ph) => ph.type === k) && !phAfter(k)).map((k) => text({ type: k, ...s.phBox![k]!, size: 18 }))}
        {s.shapes.filter((sh) => !sh.hidden || p.showHidden).flatMap((sh) => [(
          <div key={sh.id} data-sh={sh.id} className={'sl-shape' + (p.selected === sh.id ? ' sel' : '') + (sh.kind === 'keep' ? ' keep' : '') + (sh.kind === 'table' ? ' tbl' : '') + (sh.hidden ? ' ghost' : '')} title={sh.kind === 'keep' ? `${sh.label ?? 'Đối tượng'} – P.Office chưa chỉnh sửa được, giữ nguyên khi lưu` : sh.href ? 'Liên kết: ' + sh.href : undefined} style={{ left: sh.x, top: sh.y, width: sh.w, height: sh.h, transform: sh.rot ? `rotate(${sh.rot}deg)` : undefined, ...st(sh.id) }} data-edit={editing === sh.id ? '1' : undefined} onMouseDown={(e) => drag(e, sh, 'move')} onDoubleClick={() => { if (p.editable && canText(sh)) setEditing(sh.id); p.onShapeDblClick?.(sh.id); }} onClick={(e) => { if (p.onShapeClick && sh.href) { e.stopPropagation(); p.onShapeClick(sh); } }}>
            {sh.kind === 'table' && sh.rows ? (
              <>
                {p.editable && p.selected === sh.id && <i className="sl-move" title="Kéo để di chuyển bảng" />}
                <table className="sl-tbl" style={{ width: sh.w, height: sh.h, borderColor: sh.stroke, fontFamily: sh.font ?? m.bodyFont, fontSize: sh.textSize ? sh.textSize * (96 / 72) : 18, color: sh.textColor ?? m.textColor, fontWeight: sh.bold ? 700 : undefined, fontStyle: sh.italic ? 'italic' : undefined }}>
                  <colgroup>{(sh.colW ?? sh.rows[0].map(() => 1 / sh.rows![0].length)).map((f, i) => <col key={i} style={{ width: `${f * 100}%` }} />)}</colgroup>
                  <tbody>
                    {sh.rows.map((row, ri) => (
                      <tr key={ri} className={ri === 0 && sh.hdr ? 'hdr' : ''} style={{ ...(ri === 0 && sh.hdr && !sh.cellFmt ? { background: sh.fill, color: '#fff' } : !sh.cellFmt && sh.band !== false && (ri > 0 || !sh.hdr) ? { background: tint(sh.fill, (ri - (sh.hdr ? 1 : 0)) % 2 === 0 ? 0.6 : 0.8) } : {}), ...(sh.rowH?.length === sh.rows!.length ? { height: sh.rowH[ri] } : {}) }}>
                        {row.map((cell, ci) => {
                          // bảng đọc từ PowerPoint: tô/viền/chữ từng ô như tệp gốc; ô đã sửa chữ thì hiện chữ thường theo định dạng chữ đầu ô
                          const cf = sh.cellFmt?.[ri]?.[ci];
                          if (cf?.merged || sh.span?.[ri]?.[ci] === 0) return null;
                          const sp = sh.span?.[ri]?.[ci] || undefined;
                          const same = cf?.rich && origRows(sh)?.[ri]?.[ci] === cell;
                          const r0 = cf?.rich?.paras[0]?.runs[0];
                          const cs: CSSProperties = cf ? { background: cf.fill, borderTop: cf.bd?.[0], borderRight: cf.bd?.[1], borderBottom: cf.bd?.[2], borderLeft: cf.bd?.[3], verticalAlign: cf.anchor === 'ctr' ? 'middle' : cf.anchor === 'b' ? 'bottom' : 'top', padding: cf.mar ? `${cf.mar[1]}px ${cf.mar[2]}px ${cf.mar[3]}px ${cf.mar[0]}px` : undefined, ...(r0 && !same && cf.rich ? runCss(cf.rich, r0) : {}), ...(cf.rich && !same ? { textAlign: cf.rich.paras[0]?.algn === 'ctr' ? 'center' : cf.rich.paras[0]?.algn === 'r' ? 'right' : undefined } : {}) } : {};
                          return (
                          <td key={ci} colSpan={cf?.span?.[0] ?? sp?.[0]} rowSpan={cf?.span?.[1] ?? sp?.[1]} className={cf ? 'fmt' : undefined} style={{ borderColor: sh.stroke, ...cs }} contentEditable={p.editable} suppressContentEditableWarning
                            onMouseDown={(e) => { e.stopPropagation(); p.onSelect?.(sh.id); }} onFocus={() => p.onCellFocus?.(sh.id, ri, ci)}
                            onBlur={(e) => { const t = e.currentTarget.innerText.replace(/\n$/, ''); if (t !== cell) p.onCell?.(sh.id, ri, ci, t); }}>{same ? <RichText r={cf!.rich!} /> : cell}</td>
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
              : sh.kids ? <ShapeBody sh={sh} /> : isFileGeom(sh) ? <GeomSvg sh={sh} /> : <ShapeSvg sh={sh} selected={p.selected === sh.id} />}
            {sh.media && p.editable && <MediaEl sh={sh} scope="edit" selected={p.selected === sh.id} scale={scale} slide={size} />}
            {sh.kind === 'text' && isFileGeom(sh) && p.selected === sh.id && <i className="sl-txt-sel" />}
            {sh.href && <span className="sl-link"><Link2 size={12} /></span>}
            {!sh.kids && (() => {
              const r = shapeRichOf(sh);
              const ed = editing === sh.id;
              if (r && (sh.text || ed)) return <RichText r={r} editable={ed} autoFocus={ed} onDone={(nr) => p.onShapeDrag?.(sh.id, { rich: nr, text: plainOf(nr) || undefined })} onExit={() => setEditing(null)} />;
              if (sh.text || (ed && canText(sh))) return (
                <span className={'sl-shape-text' + (sh.kind === 'text' ? ' free' : '') + (ed ? ' editing' : '')} style={shapeTextStyle(sh)} contentEditable={ed} suppressContentEditableWarning
                  ref={(el) => { if (el && ed && document.activeElement !== el) { el.focus(); const sel = window.getSelection(); if (sel) { const rg = document.createRange(); rg.selectNodeContents(el); rg.collapse(false); sel.removeAllRanges(); sel.addRange(rg); } } }}
                  onBlur={(e) => { if (!ed) return; const t = e.currentTarget.innerText.replace(/\n$/, ''); if (t !== (sh.text ?? '')) p.onShapeDrag?.(sh.id, { text: t || undefined }); setEditing(null); }}>{sh.text}</span>
              );
              return null;
            })()}
            {sh.kind === 'keep' && !sh.kids && <span className="sl-shape-text keep-label">{sh.label ?? 'Đối tượng'}</span>}
            {badge(sh.id)}
            {p.editable && p.selected === sh.id && <i className="handle" onMouseDown={(e) => drag(e, sh, 'size')} />}
          </div>
        ), ...(['title', 'body', 'body2'] as const).filter((k) => phAfter(k) === sh.id).map((k) => { const ph = layout.ph.find((x) => x.type === k) ?? (s.phBox?.[k] ? { type: k, ...s.phBox[k]!, size: 18 } : undefined); return ph ? text(ph) : null; })])}
        {s.ink && s.ink.length > 0 && <InkLayer strokes={s.ink} size={size} />}
        {p.grid && <div className="sl-grid" />}
        {p.guides && <><div className="sl-guide v" style={{ left: size.w / 2 }} /><div className="sl-guide h" style={{ top: size.h / 2 }} /></>}
        {p.showComments && s.comments?.map((cm, i) => <button key={cm.id} className="sl-cmt" style={{ left: cm.x, top: cm.y }} title={`${cm.author}: ${cm.text}`} onMouseDown={(e) => e.stopPropagation()} onClick={() => p.onCommentClick?.(cm.id)}><MessageSquare size={12} /> {i + 1}</button>)}
        {p.overlay}
      </div>
    </div>
  );
}
