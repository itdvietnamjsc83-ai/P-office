import type { CSSProperties, ReactNode } from 'react';
import { ImageIcon } from 'lucide-react';
import type { HF, Layout, Master, Ph, Shape, SlideSize, SlideT, Stroke } from './model';
import { DEFAULT_SIZE, today } from './model';
import { chartSvg } from '../writer/chart';
import { Link2, MessageSquare } from 'lucide-react';

export type Deck = { master: Master; layouts: Layout[]; hf: HF; size?: SlideSize };
export const sizeOf = (d: Deck) => d.size ?? DEFAULT_SIZE;
export const chartTheme = (m: Master) => [m.accent, '#3C81B5', '#0F766E', '#b45309', '#6a4ce2', '#ec4647'];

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
}) {
  const { s, deck, scale } = p;
  const size = sizeOf(deck);
  const layout = deck.layouts.find((l) => l.id === s.layout) ?? deck.layouts[0];
  const m = deck.master;
  const st = (id: string) => p.animOf?.(id);
  const drag = (e: React.MouseEvent, sh: Shape, mode: 'move' | 'size') => {
    if (!p.editable) return;
    e.stopPropagation();
    e.preventDefault();
    p.onSelect?.(sh.id);
    const sx = e.clientX, sy = e.clientY;
    const mv = (ev: MouseEvent) => {
      const dx = (ev.clientX - sx) / scale, dy = (ev.clientY - sy) / scale;
      p.onShapeDrag?.(sh.id, mode === 'move' ? { x: Math.round(sh.x + dx), y: Math.round(sh.y + dy) } : { w: Math.max(20, Math.round(sh.w + dx)), h: Math.max(20, Math.round(sh.h + dy)) });
    };
    const up = () => { window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); };
    window.addEventListener('mousemove', mv);
    window.addEventListener('mouseup', up);
  };
  const badge = (id: string) => p.badges?.[id]?.length ? <span className="fx-badge">{p.badges[id].join(',')}</span> : null;
  const text = (ph: Ph) => {
    const key = ph.type as 'title' | 'body' | 'body2';
    const val = s[key];
    const lines = val.split('\n');
    const perPara = ph.type !== 'title' && lines.some((_, i) => p.animOf?.(`${key}#${i}`));
    return (
      <div
        key={s.id + key}
        className={'sl-ph' + (p.selected === key ? ' sel' : '')}
        style={{ ...phStyle(ph, m), ...st(key) }}
        contentEditable={p.editable && !perPara}
        suppressContentEditableWarning
        onFocus={() => p.onSelect?.(key)}
        onMouseDown={(e) => { if (p.editable) { e.stopPropagation(); p.onSelect?.(key); } }}
        onBlur={(e) => { const el = e.currentTarget; const b = el.querySelector<HTMLElement>('.fx-badge'); if (b) b.style.display = 'none'; const t = el.innerText.replace(/\n$/, ''); if (b) b.style.display = ''; p.onEdit?.({ [key]: t } as Partial<SlideT>); }}
      >
        {perPara ? lines.map((l, i) => <div key={i} style={st(`${key}#${i}`)}>{l || ' '}</div>) : val}
        {badge(key)}
      </div>
    );
  };
  return (
    <div className="slide-box" style={{ width: size.w * scale, height: size.h * scale }}>
      <div className="slide" style={{ transform: `scale(${scale})`, width: size.w, height: size.h, background: m.bg, color: m.textColor }} onMouseDown={() => p.onSelect?.(null)}>
        <MasterDecor deck={deck} layout={layout} num={p.num} slideIsTitle={layout.kind === 'title'} />
        {layout.ph.map((ph) => (ph.type === 'pic'
          ? <div key="pic" className="sl-pic" style={{ left: ph.x, top: ph.y, width: ph.w, height: ph.h }}><ImageIcon size={48} /><span>Ảnh</span></div>
          : text(ph)))}
        {s.shapes.filter((sh) => !sh.hidden || p.showHidden).map((sh) => (
          <div key={sh.id} className={'sl-shape' + (p.selected === sh.id ? ' sel' : '') + (sh.kind === 'keep' ? ' keep' : '') + (sh.kind === 'table' ? ' tbl' : '') + (sh.hidden ? ' ghost' : '')} title={sh.kind === 'keep' ? `${sh.label ?? 'Đối tượng'} – P.Office chưa chỉnh sửa được, giữ nguyên khi lưu` : sh.href ? 'Liên kết: ' + sh.href : undefined} style={{ left: sh.x, top: sh.y, width: sh.w, height: sh.h, transform: sh.rot ? `rotate(${sh.rot}deg)` : undefined, ...st(sh.id) }} onMouseDown={(e) => drag(e, sh, 'move')} onDoubleClick={() => p.onShapeDblClick?.(sh.id)} onClick={(e) => { if (p.onShapeClick && sh.href) { e.stopPropagation(); p.onShapeClick(sh); } }}>
            {sh.kind === 'table' && sh.rows ? (
              <>
                {p.editable && p.selected === sh.id && <i className="sl-move" title="Kéo để di chuyển bảng" />}
                <table className="sl-tbl" style={{ width: sh.w, height: sh.h, borderColor: sh.stroke, fontFamily: sh.font ?? m.bodyFont, fontSize: sh.textSize ? sh.textSize * (96 / 72) : 18, color: sh.textColor ?? m.textColor }}>
                  <colgroup>{(sh.colW ?? sh.rows[0].map(() => 1 / sh.rows![0].length)).map((f, i) => <col key={i} style={{ width: `${f * 100}%` }} />)}</colgroup>
                  <tbody>
                    {sh.rows.map((row, ri) => (
                      <tr key={ri} className={ri === 0 && sh.hdr ? 'hdr' : ''} style={ri === 0 && sh.hdr ? { background: sh.fill, color: '#fff' } : undefined}>
                        {row.map((cell, ci) => (
                          <td key={ci} style={{ borderColor: sh.stroke }} contentEditable={p.editable} suppressContentEditableWarning
                            onMouseDown={(e) => { e.stopPropagation(); p.onSelect?.(sh.id); }} onFocus={() => p.onCellFocus?.(sh.id, ri, ci)}
                            onBlur={(e) => { const t = e.currentTarget.innerText.replace(/\n$/, ''); if (t !== cell) p.onCell?.(sh.id, ri, ci, t); }}>{cell}</td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </>
            ) : sh.kind === 'chart' && sh.chart ? (
              <div className="sl-chart" dangerouslySetInnerHTML={{ __html: chartSvg({ ...sh.chart, w: sh.w, h: sh.h }, chartTheme(m)) }} />
            ) : <ShapeSvg sh={sh} selected={p.selected === sh.id} />}
            {sh.href && <span className="sl-link"><Link2 size={12} /></span>}
            {sh.text && <span className={'sl-shape-text' + (sh.kind === 'text' ? ' free' : '')} style={shapeTextStyle(sh)}>{sh.text}</span>}
            {sh.kind === 'keep' && <span className="sl-shape-text keep-label">{sh.label ?? 'Đối tượng'}</span>}
            {badge(sh.id)}
            {p.editable && p.selected === sh.id && <i className="handle" onMouseDown={(e) => drag(e, sh, 'size')} />}
          </div>
        ))}
        {s.ink && s.ink.length > 0 && <InkLayer strokes={s.ink} size={size} />}
        {p.grid && <div className="sl-grid" />}
        {p.guides && <><div className="sl-guide v" style={{ left: size.w / 2 }} /><div className="sl-guide h" style={{ top: size.h / 2 }} /></>}
        {p.showComments && s.comments?.map((cm, i) => <button key={cm.id} className="sl-cmt" style={{ left: cm.x, top: cm.y }} title={`${cm.author}: ${cm.text}`} onMouseDown={(e) => e.stopPropagation()} onClick={() => p.onCommentClick?.(cm.id)}><MessageSquare size={12} /> {i + 1}</button>)}
        {p.overlay}
      </div>
    </div>
  );
}
