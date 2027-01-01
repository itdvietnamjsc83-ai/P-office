/* Chèn › Chụp màn hình: ảnh nhỏ của các cửa sổ đang mở để chọn, và Cắt một vùng màn hình (kéo chọn ngay trên ảnh vừa chụp). */
import { useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { Crop, MonitorUp } from 'lucide-react';
import { notify } from './ui';
import { isDesktop, shotScreen, shotWindow, shotWindows, type ShotWin } from './desktop';

const fail = (e: unknown) => { const m = String((e as Error)?.message ?? e); notify(/NotAllowed|Permission|denied/i.test(m) ? 'Chưa chụp được màn hình: chưa được cấp quyền (macOS: Cài đặt hệ thống › Quyền riêng tư › Ghi màn hình).' : `Chưa chụp được màn hình: ${m}`); };
type Rc = { x: number; y: number; w: number; h: number };
/** at: chỗ mở bảng (góc dưới bên trái của nút) */
export function ScreenshotPanel(p: { at: { x: number; y: number }; onClose: () => void; onShot: (url: string, name: string) => void }) {
  const [wins, setWins] = useState<ShotWin[] | null | undefined>(undefined), [pic, setPic] = useState<string | null>(null), [busy, setBusy] = useState(false), box = useRef<HTMLDivElement>(null);
  useEffect(() => { let on = true; if (isDesktop()) void shotWindows().then((w) => on && setWins(w)); else setWins(null); return () => { on = false; }; }, []);
  useEffect(() => {
    if (pic || busy) return; const out = (e: Event) => { if (!box.current?.contains(e.target as Node)) p.onClose(); }, key = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.stopPropagation(); p.onClose(); } };
    const t = setTimeout(() => document.addEventListener('mousedown', out, true), 0); document.addEventListener('keydown', key, true); return () => { clearTimeout(t); document.removeEventListener('mousedown', out, true); document.removeEventListener('keydown', key, true); };
  });
  const run = async (f: () => Promise<string>, then: (u: string) => void) => { setBusy(true); try { then(await f()); } catch (e) { fail(e); p.onClose(); } finally { setBusy(false); } };
  const clip = () => void run(shotScreen, setPic), whole = () => void run(shotScreen, (u) => { p.onShot(u, 'Ảnh chụp màn hình'); p.onClose(); });
  if (pic) return createPortal(<ClipView src={pic} onClose={p.onClose} onOk={(u) => { p.onShot(u, 'Ảnh cắt từ màn hình'); p.onClose(); }} />, document.body);
  if (busy) return null;
  return createPortal(
    <div className="pop-menu shot-menu" ref={box} role="menu" style={{ position: 'fixed', left: Math.max(8, Math.min(p.at.x, innerWidth - 470)), top: Math.min(p.at.y, innerHeight - 200) }}>
      <div className="shot-h">Cửa sổ đang mở</div>
      {wins === undefined ? <div className="shot-none">Đang tìm các cửa sổ…</div> : wins?.length ? <div className="shot-grid">{wins.map((w) => (
        <button key={w.id} title={w.title} onClick={() => void run(() => shotWindow(w.id), (u) => { p.onShot(u, w.title); p.onClose(); })}><span><img src={'data:image/png;base64,' + w.thumb} alt="" /></span><em>{w.title}</em></button>
      ))}</div> : wins ? <div className="shot-none">Không có cửa sổ nào khác đang mở.</div> : <button className="pm-item" onClick={whole}><span className="ic"><MonitorUp size={16} strokeWidth={1.5} /></span>Chọn cửa sổ hoặc màn hình để chụp…</button>}
      <div className="pm-sep" />
      <button className="pm-item" onClick={clip}><span className="ic"><Crop size={16} strokeWidth={1.5} /></span>Cắt một vùng màn hình</button>
    </div>, document.body);
}
/** ảnh màn hình phủ kín cửa sổ, kéo để chọn vùng; Esc để thôi, Enter lấy cả màn hình */
function ClipView(p: { src: string; onClose: () => void; onOk: (u: string) => void }) {
  const [r, setR] = useState<Rc | null>(null), st = useRef<[number, number] | null>(null), img = useRef<HTMLImageElement>(null);
  const cut = (q: Rc | null) => { const im = img.current; if (!im) return; const b = im.getBoundingClientRect(), k = im.naturalWidth / b.width, c = document.createElement('canvas'), a = q ? { x: (q.x - b.left) * k, y: (q.y - b.top) * k, w: q.w * k, h: q.h * k } : { x: 0, y: 0, w: im.naturalWidth, h: im.naturalHeight }; c.width = Math.max(1, Math.round(a.w)); c.height = Math.max(1, Math.round(a.h)); c.getContext('2d')!.drawImage(im, a.x, a.y, a.w, a.h, 0, 0, c.width, c.height); p.onOk(c.toDataURL('image/png')); };
  useEffect(() => { const k = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); p.onClose(); } if (e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); cut(null); } }; document.addEventListener('keydown', k, true); return () => document.removeEventListener('keydown', k, true); });
  const to = (e: React.PointerEvent): Rc => { const b = img.current!.getBoundingClientRect(), [a, c] = st.current!, x = Math.min(b.right, Math.max(b.left, e.clientX)), y = Math.min(b.bottom, Math.max(b.top, e.clientY)); return { x: Math.min(a, x), y: Math.min(c, y), w: Math.abs(x - a), h: Math.abs(y - c) }; };
  return (
    <div className="shot-clip" onPointerDown={(e) => { const b = img.current!.getBoundingClientRect(); st.current = [Math.min(b.right, Math.max(b.left, e.clientX)), Math.min(b.bottom, Math.max(b.top, e.clientY))]; e.currentTarget.setPointerCapture(e.pointerId); setR(null); }}
      onPointerMove={(e) => { if (st.current) setR(to(e)); }} onPointerUp={(e) => { if (!st.current) return; const q = to(e); st.current = null; if (q.w > 4 && q.h > 4) cut(q); else setR(null); }}>
      <img ref={img} src={p.src} alt="" draggable={false} />
      {r && <i style={{ left: r.x, top: r.y, width: r.w, height: r.h }} />}
      <p>Kéo để chọn vùng cần lấy. Enter: lấy cả màn hình. Esc: thôi.</p>
    </div>
  );
}
/** chỗ mở bảng từ nút vừa bấm */
export const underButton = (): { x: number; y: number } => { const b = ((window.event?.target as Element | null)?.closest?.('button') ?? document.activeElement)?.getBoundingClientRect(); return b ? { x: b.left, y: b.bottom + 4 } : { x: 200, y: 160 }; };
