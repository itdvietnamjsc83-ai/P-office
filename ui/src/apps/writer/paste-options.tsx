/* Nút "Tùy chọn dán" hiện cạnh chỗ vừa dán: đổi chế độ dán của lần dán đó */
import { useEffect, useState } from 'react';
import { ChevronDown, ClipboardPaste } from 'lucide-react';
import { PASTE_MODES, type PasteMode } from './paste-mode';

/** at: khối chứa cuối phần vừa dán; x: hoành độ con trỏ khi vừa dán; host: vùng cuộn */
export function PasteOptions(p: { at: () => HTMLElement | null; x: number; host: HTMLElement; mode: PasteMode | null; onPick: (m: PasteMode) => void; onClose: () => void }) {
  const [pos, setPos] = useState<{ x: number; y: number } | null>(null), [open, setOpen] = useState(false);
  useEffect(() => {
    const put = () => {
      const el = p.at(); if (!el?.isConnected) { p.onClose(); return; }
      const r = el.getBoundingClientRect(), h = p.host.getBoundingClientRect(), y = r.bottom + 3;
      setPos(y < h.top + 4 || y > h.bottom - 30 ? null : { x: Math.min(Math.max(p.x, h.left + 4), h.right - 70), y });
    };
    const tm = setTimeout(put, 120), away = (e: Event) => { if (!(e.target as HTMLElement).closest?.('.paste-opt')) p.onClose(); };
    // Esc hoặc gõ tiếp: ẩn nút, không chặn phím; Ctrl một mình: mở danh sách
    const key = (e: KeyboardEvent) => { if (['Shift', 'Alt', 'Meta', 'Control'].includes(e.key) || (e.target as HTMLElement).closest?.('.paste-opt')) return; p.onClose(); };
    p.host.addEventListener('scroll', put); window.addEventListener('resize', put); window.addEventListener('keydown', key, true); window.addEventListener('mousedown', away, true);
    return () => { clearTimeout(tm); p.host.removeEventListener('scroll', put); window.removeEventListener('resize', put); window.removeEventListener('keydown', key, true); window.removeEventListener('mousedown', away, true); };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  if (!pos) return null;
  return (
    <div className="paste-opt" style={{ left: pos.x, top: pos.y }} onKeyDown={(e) => { if (e.key === 'Escape') p.onClose(); }}>
      <button title="Tùy chọn dán" aria-label="Tùy chọn dán" aria-expanded={open} onMouseDown={(e) => e.preventDefault()} onClick={() => setOpen((v) => !v)}><ClipboardPaste size={14} strokeWidth={1.6} /><ChevronDown size={11} /></button>
      {open && <div className="paste-opt-list" role="menu">{PASTE_MODES.map((m) => <button key={m.id} role="menuitemradio" aria-checked={p.mode === m.id} className={p.mode === m.id ? 'on' : ''} onMouseDown={(e) => e.preventDefault()} onClick={() => p.onPick(m.id)}>{m.label}</button>)}</div>}
    </div>
  );
}
