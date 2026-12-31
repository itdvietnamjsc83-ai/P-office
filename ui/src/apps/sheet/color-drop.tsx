import { useState } from 'react';
import { PopupMenu, type MenuItem } from '../../shell/Menu';
import { colorItems } from '../../shell/colors';

/** nút chọn màu thả xuống (Tự động + bảng màu dùng chung) */
export function ColorDrop(p: { value?: string; auto: string; autoColor?: string; theme?: string[]; onChange: (c: string | undefined) => void; label: string; disabled?: boolean }) {
  const [m, setM] = useState<{ x: number; y: number } | null>(null);
  const items: MenuItem[] = [{ label: p.auto, onClick: () => p.onChange(undefined), checked: !p.value }, { sep: true }, ...colorItems((c) => p.onChange(c || undefined), { theme: p.theme, current: p.value })];
  return (
    <>
      <button type="button" className="fc-color" aria-label={p.label} disabled={p.disabled} onClick={(e) => { const r = e.currentTarget.getBoundingClientRect(); setM({ x: r.left, y: r.bottom + 2 }); }}>
        <span className="fc-sw" style={{ background: p.value ?? p.autoColor ?? '#000000' }} /><span className="fc-cl">{p.value ? p.value.toUpperCase() : p.auto}</span><span className="fc-dd">▾</span>
      </button>
      {m && <PopupMenu x={m.x} y={m.y} cols={10} items={items} onClose={() => setM(null)} />}
    </>
  );
}
