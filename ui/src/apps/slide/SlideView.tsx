import type { CSSProperties, ReactNode } from 'react';
import { ImageIcon } from 'lucide-react';
import type { HF, Layout, Master, Ph, Shape, SlideT, Stroke } from './model';
import { today } from './model';

export type Deck = { master: Master; layouts: Layout[]; hf: HF };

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

export function InkLayer({ strokes }: { strokes: Stroke[] }) {
  return (
    <svg className="ink" width="960" height="540" viewBox="0 0 960 540">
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
}) {
  const { s, deck, scale } = p;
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
        onBlur={(e) => p.onEdit?.({ [key]: e.currentTarget.innerText } as Partial<SlideT>)}
      >
        {perPara ? lines.map((l, i) => <div key={i} style={st(`${key}#${i}`)}>{l || ' '}</div>) : val}
        {badge(key)}
      </div>
    );
  };
  return (
    <div className="slide-box" style={{ width: 960 * scale, height: 540 * scale }}>
      <div className="slide" style={{ transform: `scale(${scale})`, background: m.bg, color: m.textColor }} onMouseDown={() => p.onSelect?.(null)}>
        <MasterDecor deck={deck} layout={layout} num={p.num} slideIsTitle={layout.kind === 'title'} />
        {layout.ph.map((ph) => (ph.type === 'pic'
          ? <div key="pic" className="sl-pic" style={{ left: ph.x, top: ph.y, width: ph.w, height: ph.h }}><ImageIcon size={48} /><span>Ảnh</span></div>
          : text(ph)))}
        {s.shapes.map((sh) => (
          <div key={sh.id} className={'sl-shape' + (p.selected === sh.id ? ' sel' : '') + (sh.kind === 'keep' ? ' keep' : '')} title={sh.kind === 'keep' ? `${sh.label ?? 'Đối tượng'} – P.Office chưa chỉnh sửa được, giữ nguyên khi lưu` : undefined} style={{ left: sh.x, top: sh.y, width: sh.w, height: sh.h, transform: sh.rot ? `rotate(${sh.rot}deg)` : undefined, ...st(sh.id) }} onMouseDown={(e) => drag(e, sh, 'move')}>
            <ShapeSvg sh={sh} selected={p.selected === sh.id} />
            {sh.text && <span className={'sl-shape-text' + (sh.kind === 'text' ? ' free' : '')} style={shapeTextStyle(sh)}>{sh.text}</span>}
            {sh.kind === 'keep' && <span className="sl-shape-text keep-label">{sh.label ?? 'Đối tượng'}</span>}
            {badge(sh.id)}
            {p.editable && p.selected === sh.id && <i className="handle" onMouseDown={(e) => drag(e, sh, 'size')} />}
          </div>
        ))}
        {s.ink && s.ink.length > 0 && <InkLayer strokes={s.ink} />}
        {p.overlay}
      </div>
    </div>
  );
}
