import { ImageIcon } from 'lucide-react';
import type { Layout, Ph } from './model';
import { MasterDecor, phStyle, sizeOf, type Deck } from './SlideView';

const SAMPLE: Record<Ph['type'], string> = {
  title: 'Bấm để sửa kiểu tiêu đề mẫu',
  body: '• Bấm để sửa kiểu văn bản mẫu\n   – Cấp hai\n      – Cấp ba',
  body2: '• Bấm để sửa kiểu văn bản mẫu\n   – Cấp hai',
  pic: 'Ảnh',
};

/** Vẽ Master (layout = null) hoặc một bố cục con ở chế độ sửa mẫu: chỗ giữ chỗ kéo/đổi cỡ được */
export function MasterCanvas({ deck, layout, scale, sel, onSel, onPh, editable }: {
  deck: Deck; layout: Layout; scale: number; sel?: number | null; onSel?: (i: number | null) => void;
  onPh?: (i: number, p: Partial<Ph>) => void; editable?: boolean;
}) {
  const drag = (e: React.MouseEvent, i: number, mode: 'move' | 'size') => {
    if (!editable) return;
    e.stopPropagation();
    e.preventDefault();
    onSel?.(i);
    const ph = layout.ph[i];
    const sx = e.clientX, sy = e.clientY;
    const mv = (ev: MouseEvent) => {
      const dx = Math.round((ev.clientX - sx) / scale), dy = Math.round((ev.clientY - sy) / scale);
      onPh?.(i, mode === 'move' ? { x: ph.x + dx, y: ph.y + dy } : { w: Math.max(40, ph.w + dx), h: Math.max(30, ph.h + dy) });
    };
    const up = () => { window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); };
    window.addEventListener('mousemove', mv);
    window.addEventListener('mouseup', up);
  };
  return (
    <div className="slide-box" style={{ width: sizeOf(deck).w * scale, height: sizeOf(deck).h * scale }}>
      <div className="slide master" style={{ transform: `scale(${scale})`, width: sizeOf(deck).w, height: sizeOf(deck).h, background: layout.bgCss ?? deck.master.bgCss ?? deck.master.bg }} onMouseDown={() => onSel?.(null)}>
        <MasterDecor deck={deck} layout={layout} />
        {layout.ph.map((ph, i) => (
          <div key={i} className={'mph' + (sel === i ? ' sel' : '')} style={{ ...phStyle(ph, deck.master), fontSize: ph.type === 'title' ? ph.size : ph.size * 0.85 }} onMouseDown={(e) => drag(e, i, 'move')}>
            {ph.type === 'pic' ? <div className="mph-pic"><ImageIcon size={40} /> Ảnh</div> : <span>{SAMPLE[ph.type]}</span>}
            {editable && sel === i && <i className="handle" onMouseDown={(e) => drag(e, i, 'size')} />}
          </div>
        ))}
      </div>
    </div>
  );
}
