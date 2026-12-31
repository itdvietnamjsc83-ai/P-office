/** Mô hình 3D trên trang Writer: ảnh PNG có data-m3 (nội dung GLB), data-m3v (góc nhìn), data-m3g (tâm, cỡ của mô hình), data-m3r (cỡ khung lúc vẽ).
 *  Nút tròn ở giữa khung chọn kéo để xoay; thả tay thì vẽ lại ảnh. */
import { useRef } from 'react';
import { srcData } from '../../shell/blobs';
import { glbMesh, modelPng, parseView, renderModel, turn, viewStr, type Mesh, type View } from '../../shell/model3d';
import { notify } from '../../shell/ui';
import { t as t18 } from '../../i18n/core';

const cache = new Map<string, Promise<Mesh>>();
/** Lưới của mô hình; giữ ba mô hình dùng gần nhất */
export function meshOf(el: HTMLElement): Promise<Mesh> {
  const k = el.dataset.m3 ?? ''; let p = cache.get(k); cache.delete(k);
  if (!p) { const d = srcData(k); p = d ? glbMesh(d.bytes) : Promise.reject(new Error('Không tìm thấy dữ liệu của mô hình này.')); p.catch(() => cache.delete(k)); }
  cache.set(k, p); while (cache.size > 3) cache.delete(cache.keys().next().value!);
  return p;
}
export const keepMesh = (key: string, m: Mesh) => { cache.set(key, Promise.resolve(m)); };
export const meshGeo = (m: Mesh) => [...m.c, m.size, m.rad].map((x) => +x.toPrecision(9)).join(',');
const boxOf = (el: HTMLElement): [number, number] => [parseFloat(el.style.width) || el.offsetWidth || 300, parseFloat(el.style.height) || el.offsetHeight || 220];
/** Vẽ lại ảnh theo góc nhìn v và cỡ khung hiện tại */
export function paintModel(el: HTMLElement, m: Mesh, v: View) {
  const [w, h] = boxOf(el); el.setAttribute('src', modelPng(m, v, w, h)); el.dataset.m3v = viewStr(v); el.dataset.m3g = meshGeo(m); el.dataset.m3r = `${Math.round(w)},${Math.round(h)}`;
}
export const viewModel = async (el: HTMLElement, v: View) => { const m = await meshOf(el); if (el.isConnected) paintModel(el, m, v); };
/** Khung đã bị kéo lệch tỉ lệ, hoặc to hơn nhiều so với lúc vẽ → vẽ lại, mô hình không bị bẹt, không nhòe */
export const staleModel = (el: HTMLElement) => { const [w, h] = boxOf(el), [a, b] = (el.dataset.m3r ?? '').split(',').map(Number); return !!(a && b) && (Math.abs(w / h / (a / b) - 1) > 0.02 || w > a * 1.4 || h > b * 1.4); };

export function ModelKnob(p: { el: HTMLElement; onDone: () => void }) {
  const cv = useRef<HTMLCanvasElement>(null);
  const start = (e: React.MouseEvent) => {
    if (e.button !== 0) return; e.preventDefault(); e.stopPropagation();
    const { el } = p, r = el.getBoundingClientRect(), v0 = parseView(el.dataset.m3v), [w, h] = boxOf(el), z = r.width / w || 1, side = Math.min(r.width, r.height) || 100;
    let m: Mesh | null = null, x = e.clientX, y = e.clientY, raf = 0, moved = false, over = false; const x0 = x, y0 = y, vis = el.style.visibility;
    const at = () => turn(v0, x - x0, y - y0, side);
    const draw = () => {
      raf = 0; const c = cv.current; if (over || !m || !c || !moved) return;
      const k = Math.min(1.5, 900 / Math.max(w * z, h * z), m.n > 4e5 ? 0.6 : 2), W = Math.max(8, Math.round(w * z * k)), H = Math.max(8, Math.round(h * z * k));
      c.width = W; c.height = H; c.getContext('2d')!.putImageData(renderModel(m, at(), W, H), 0, 0); c.style.display = 'block'; el.style.visibility = 'hidden';
    };
    const want = () => { if (!raf) raf = requestAnimationFrame(draw); };
    const mv = (q: MouseEvent) => { x = q.clientX; y = q.clientY; if (Math.hypot(x - x0, y - y0) > 2) moved = true; want(); };
    const end = (keep: boolean) => {
      over = true; cancelAnimationFrame(raf); window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); window.removeEventListener('keydown', key, true);
      const off = () => { el.style.visibility = vis; if (cv.current) cv.current.style.display = 'none'; };
      if (!keep || !moved) return off();
      void mesh.then((q) => { off(); if (!el.isConnected) return; paintModel(el, q, at()); p.onDone(); }, off);
    };
    const up = (q: MouseEvent) => { q.stopPropagation(); x = q.clientX; y = q.clientY; end(true); }, key = (q: KeyboardEvent) => { if (q.key === 'Escape') { q.preventDefault(); q.stopPropagation(); end(false); } };
    window.addEventListener('mousemove', mv); window.addEventListener('mouseup', up); window.addEventListener('keydown', key, true);
    const mesh = meshOf(el); mesh.then((q) => { m = q; want(); }, (q) => notify(t18(q instanceof Error ? q.message : 'Không đọc được mô hình này.')));
  };
  return <>
    <canvas ref={cv} className="m3-live" />
    <button type="button" className="m3-knob" title="Kéo nút này để xoay mô hình" aria-label="Kéo nút này để xoay mô hình" onMouseDown={start} onClick={(e) => e.stopPropagation()}><svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M4 12a8 8 0 1 1 2.6 5.9" /><path d="M1.5 9 4 12.2 7 9.4" /></svg></button>
  </>;
}
