/* Cắt xén ảnh ngay trên trang: phần bị cắt hiện mờ, kéo 8 tay nắm (chuột hoặc ngón tay) để cắt; Enter hoặc bấm ra ngoài là xong, Esc bỏ. */
import { useEffect, useRef, useState } from 'react';
import { cropOf, setCrop, type Crop } from './pic-ops';

const H: [string, number, number][] = [['nw', -1, -1], ['n', 0, -1], ['ne', 1, -1], ['e', 1, 0], ['se', 1, 1], ['s', 0, 1], ['h-sw', -1, 1], ['w', -1, 0]];
export function CropBox(p: { img: HTMLImageElement; host: HTMLElement; onDone: (changed: boolean) => void }) {
  const c0 = useRef(cropOf(p.img)), [c, setC] = useState<Crop>(c0.current), cur = useRef(c); cur.current = c;
  // hệ tọa độ của host (đã bỏ thu phóng); khung ảnh đo khi bỏ xoay
  const g = useRef<{ x: number; y: number; fw: number; fh: number; z: number; rot: number; fh1: number; fv: number } | null>(null);
  if (!g.current) {
    const e = p.img, t = e.style.transform; e.style.transform = ''; const r = e.getBoundingClientRect(); e.style.transform = t;
    const hr = p.host.getBoundingClientRect(), z = hr.width / (p.host.offsetWidth || 1) || 1, [l, tp, rr, b] = c0.current, w = r.width / z, h = r.height / z, fw = w / (1 - (l + rr) / 100), fh = h / (1 - (tp + b) / 100);
    g.current = { x: (r.left - hr.left) / z - (fw * l) / 100, y: (r.top - hr.top) / z - (fh * tp) / 100, fw, fh, z, rot: +(e.dataset.rot ?? 0), fh1: e.dataset.fh === '1' ? -1 : 1, fv: e.dataset.fv === '1' ? -1 : 1 };
  }
  const q = g.current, end = useRef<(keep: boolean) => void>(() => undefined);
  end.current = (keep) => { const ch = keep && cur.current.some((v, i) => Math.abs(v - c0.current[i]) > 0.05); p.img.style.visibility = ''; if (ch) setCrop(p.img, cur.current); p.onDone(ch); };
  const box = useRef<HTMLDivElement | null>(null);
  useEffect(() => {
    p.img.style.visibility = 'hidden';
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape' || e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); end.current(e.key === 'Enter'); } };
    const out = (e: Event) => { if (!(e.target instanceof Node && box.current?.contains(e.target))) { e.preventDefault(); e.stopPropagation(); end.current(true); } };
    window.addEventListener('keydown', key, true); const t = setTimeout(() => window.addEventListener('pointerdown', out, true));
    return () => { p.img.style.visibility = ''; clearTimeout(t); window.removeEventListener('keydown', key, true); window.removeEventListener('pointerdown', out, true); };
  }, [p.img]);
  const start = (e: React.PointerEvent, hx: number, hy: number) => {
    e.preventDefault(); e.stopPropagation(); const el = e.currentTarget as HTMLElement, x0 = e.clientX, y0 = e.clientY, s = [...cur.current] as Crop; el.setPointerCapture(e.pointerId);
    const a = (-q.rot * Math.PI) / 180, MIN = 4;
    const mv = (ev: PointerEvent) => {
      const dx0 = (ev.clientX - x0) / q.z, dy0 = (ev.clientY - y0) / q.z, dx = ((dx0 * Math.cos(a) - dy0 * Math.sin(a)) * q.fh1 * 100) / q.fw, dy = ((dx0 * Math.sin(a) + dy0 * Math.cos(a)) * q.fv * 100) / q.fh, n = [...s] as Crop, cl = (v: number, o: number) => Math.max(0, Math.min(100 - MIN - o, v));
      if (hx < 0) n[0] = cl(s[0] + dx, s[2]); if (hx > 0) n[2] = cl(s[2] - dx, s[0]); if (hy < 0) n[1] = cl(s[1] + dy, s[3]); if (hy > 0) n[3] = cl(s[3] - dy, s[1]);
      if (!hx && !hy) { n[0] = Math.max(0, Math.min(s[0] + s[2], s[0] + dx)); n[2] = s[0] + s[2] - n[0]; n[1] = Math.max(0, Math.min(s[1] + s[3], s[1] + dy)); n[3] = s[1] + s[3] - n[1]; }
      setC(n);
    };
    const up = () => { el.removeEventListener('pointermove', mv); el.removeEventListener('pointerup', up); el.removeEventListener('pointercancel', up); };
    el.addEventListener('pointermove', mv); el.addEventListener('pointerup', up); el.addEventListener('pointercancel', up);
  };
  const [l, t, r, b] = c, w = q.fw * (1 - (l + r) / 100), h = q.fh * (1 - (t + b) / 100), x = (q.fw * l) / 100, y = (q.fh * t) / 100, [l0, t0, r0, b0] = c0.current;
  return (
    <div ref={box} className="crop-box" style={{ ['--k' as string]: 1 / q.z, left: q.x, top: q.y, width: q.fw, height: q.fh, transform: `rotate(${q.rot}deg) scale(${q.fh1}, ${q.fv})`, transformOrigin: `${(q.fw * (l0 + 100 - r0)) / 200}px ${(q.fh * (t0 + 100 - b0)) / 200}px` }} onDoubleClick={() => end.current(true)}>
      <img src={p.img.src} alt="" draggable={false} />
      <div className="crop-in" style={{ left: x, top: y, width: w, height: h }} onPointerDown={(e) => start(e, 0, 0)}>
        <img src={p.img.src} alt="" draggable={false} style={{ left: -x, top: -y, width: q.fw, height: q.fh, clipPath: `inset(${t}% ${r}% ${b}% ${l}%)` }} />
        {H.map(([k, hx, hy]) => <i key={k} className={'crop-h ' + k} title="Kéo để cắt ảnh" onPointerDown={(e) => start(e, hx, hy)} />)}
      </div>
    </div>
  );
}
