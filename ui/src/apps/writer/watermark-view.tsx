/* Hình mờ: lớp vẽ sau chữ trên từng trang và hộp thoại Hình mờ */
import { raw } from '../../i18n/raw';
import { useState } from 'react';
import { ColorField } from '../../shell/colors';
import { ImagePlus } from 'lucide-react';
import { Dialog } from '../../shell/ui';
import { useFontList } from '../../shell/fonts';
import type { Watermark } from './design';
import { inkBox, normAngle, textSize } from './watermark';

const PT = 96 / 72;
export type WmArea = { w: number; h: number };
/** Khung hình mờ (pt): theo tệp, hoặc tự vừa vùng chữ */
export const wmSize = (w: Watermark, a: WmArea) => (w.w && w.h ? { w: w.w, h: w.h } : textSize(w, a.w, a.h));

/** area: vùng chữ (pt) của tài liệu; dx, dy: tâm vùng chữ so với tâm trang (px); k: hệ số thu nhỏ (xem trước) */
export function WmLayer(p: { w: Watermark; area: WmArea; dx?: number; dy?: number; k?: number }) {
  const { w } = p, s = wmSize(w, p.area), k = (p.k ?? 1) * PT, W = s.w * k, H = s.h * k;
  const off = w.page ? '' : `translate(${p.dx ?? 0}px, ${p.dy ?? 0}px) `;
  const st: React.CSSProperties = { transform: `${off}rotate(${w.rot}deg)`, flex: 'none', display: 'block' };
  if (w.img) return <div className="wm" aria-hidden="true"><img src={w.img} alt="" style={{ ...st, width: W, height: H, maxWidth: 'none', ...(w.wash ? { filter: 'contrast(.3) brightness(1.7)' } : {}) }} /></div>;
  const b = inkBox(w.text || ' ', w.font);
  return (
    <div className="wm" aria-hidden="true">
      <svg width={W} height={H} viewBox={`${-b.left} ${-b.asc} ${b.w} ${b.asc + b.desc}`} preserveAspectRatio="none" style={{ ...st, overflow: 'visible' }}>
        <text x={0} y={0} fontSize={100} fontFamily={`'${w.font}', serif`} fill={w.color} fillOpacity={w.opacity} style={{ whiteSpace: 'pre' }}>{raw(w.text)}</text>
      </svg>
    </div>
  );
}

const DIRS: [number, string][] = [[315, 'Chéo lên'], [45, 'Chéo xuống'], [0, 'Ngang'], [270, 'Dọc, đọc từ dưới lên'], [90, 'Dọc, đọc từ trên xuống']];
const SIZES = [36, 40, 44, 48, 54, 60, 66, 72, 80, 90, 96, 105, 120, 144];
const TEXTS = ['BẢN NHÁP', 'MẬT', 'TỐI MẬT', 'KHẨN', 'HỎA TỐC', 'MẪU', 'KHÔNG SAO CHÉP', 'TÀI LIỆU NỘI BỘ', 'DỰ THẢO'];
const load = (f: File) => new Promise<{ src: string; w: number; h: number }>((ok, bad) => {
  const r = new FileReader(); r.onerror = () => bad(new Error('đọc tệp ảnh lỗi'));
  r.onload = () => {
    const im = new Image(); im.onerror = () => bad(new Error('ảnh không đọc được'));
    im.onload = () => {
      const w = im.naturalWidth || 600, h = im.naturalHeight || 400;
      if (/^data:image\/(png|jpeg|gif)/.test(String(r.result))) { ok({ src: String(r.result), w, h }); return; }
      const cv = document.createElement('canvas'); cv.width = w; cv.height = h; cv.getContext('2d')!.drawImage(im, 0, 0, w, h); ok({ src: cv.toDataURL('image/png'), w, h }); // Word không đọc SVG, WebP trong VML
    };
    im.src = String(r.result);
  };
  r.readAsDataURL(f);
});

export function WatermarkDialog(p: { value: Watermark | null; area: WmArea; page: WmArea; onClose: () => void; onApply: (w: Watermark | null) => void }) {
  const [w, setW] = useState<Watermark>(p.value ?? { text: 'BẢN NHÁP', color: '#94A3B8', opacity: 0.5, rot: 315, font: 'Arial' });
  const [kind, setKind] = useState<'text' | 'img'>(p.value?.img ? 'img' : 'text');
  const [free, setFree] = useState(!DIRS.some(([a]) => a === (p.value?.rot ?? 315)));
  const [ang, setAng] = useState(String(p.value?.rot ?? 315));
  const [nat, setNat] = useState<{ w: number; h: number } | null>(p.value?.img && p.value.w && p.value.h ? { w: p.value.w / 0.75, h: p.value.h / 0.75 } : null);
  const [scale, setScale] = useState('auto');
  const [err, setErr] = useState('');
  const FONTS = useFontList([w.font]);
  // đổi chữ, phông, cỡ, góc: tính lại khung theo vùng chữ
  const upd = (v: Partial<Watermark>) => setW((x) => ({ ...x, ...v, ...(x.img ? {} : { w: undefined, h: undefined }) }));
  const imgBox = (n: { w: number; h: number }, sc: string, rot: number) => {
    const a = (rot * Math.PI) / 180, c = Math.abs(Math.cos(a)), s = Math.abs(Math.sin(a)), nw = n.w * 0.75, nh = n.h * 0.75;
    const k = sc === 'auto' ? Math.min(p.area.w / (nw * c + nh * s), p.area.h / (nw * s + nh * c)) : +sc / 100;
    return { w: Math.round(nw * k * 100) / 100, h: Math.round(nh * k * 100) / 100 };
  };
  const turn = (a: number) => { const r = normAngle(a); setAng(String(r).replace('.', ',')); if (w.img) setW((x) => ({ ...x, rot: r, ...(nat && scale === 'auto' ? imgBox(nat, scale, r) : {}) })); else upd({ rot: r }); };
  const cur: Watermark = kind === 'text' ? { ...w, img: undefined, wash: undefined } : w;
  const ok = kind === 'text' ? !!w.text.trim() : !!w.img;
  const k = Math.min(200 / p.page.h, 380 / p.page.w);
  return (
    <Dialog title="Hình mờ" onClose={p.onClose} width={560} footer={<><button className="btn" onClick={() => p.onApply(null)}>Không có hình mờ</button><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!ok} onClick={() => p.onApply(cur)}>OK</button></>}>
      <div className="wm-dlg">
        <div>
          <div className="seg wm-kind">
            <button className={kind === 'text' ? 'on' : ''} onClick={() => { setKind('text'); setW((x) => ({ ...x, img: undefined, wash: undefined, w: undefined, h: undefined, text: x.text || 'BẢN NHÁP', opacity: x.img ? 0.5 : x.opacity })); }}>Hình mờ chữ</button>
            <button className={kind === 'img' ? 'on' : ''} onClick={() => setKind('img')}>Hình mờ ảnh</button>
          </div>
          {kind === 'text' ? <>
            <label className="field">Văn bản<input value={w.text} list="wm-texts" onChange={(e) => upd({ text: e.target.value })} /></label>
            <datalist id="wm-texts">{TEXTS.map((t) => <option key={t} value={t} />)}</datalist>
            <div className="form-grid">
              <label className="field">Phông<select value={w.font} onChange={(e) => upd({ font: e.target.value })}>{FONTS.map((f) => <option key={f}>{f}</option>)}</select></label>
              <label className="field">Cỡ chữ<input value={w.size ? String(w.size).replace('.', ',') : ''} placeholder="Tự động" list="wm-sizes" inputMode="decimal" onChange={(e) => { const v = parseFloat(e.target.value.replace(',', '.')); upd({ size: v > 0 ? Math.min(600, v) : undefined }); }} /></label>
              <datalist id="wm-sizes">{SIZES.map((s) => <option key={s} value={s} />)}</datalist>
              <label className="field">Màu<ColorField label="Màu chữ mờ" value={w.color} onChange={(c) => setW((x) => ({ ...x, color: c }))} /></label>
              <label className="field">Độ đậm: {Math.round(w.opacity * 100)}%<input type="range" min={0.05} max={1} step={0.05} value={w.opacity} onChange={(e) => setW((x) => ({ ...x, opacity: +e.target.value }))} /></label>
            </div>
          </> : <>
            <label className="btn wm-pick"><ImagePlus size={14} /> {w.img ? 'Đổi ảnh…' : 'Chọn ảnh…'}<input type="file" accept="image/*" hidden onChange={(e) => { const f = e.target.files?.[0]; e.target.value = ''; if (!f) return; load(f).then((r) => { const n = { w: r.w, h: r.h }; setNat(n); setErr(''); setW((x) => ({ ...x, img: r.src, wash: x.img ? x.wash : true, text: '', opacity: 1, size: undefined, ...imgBox(n, scale, x.rot) })); }).catch((x: Error) => setErr(`Không dùng được ảnh này: ${x.message}.`)); }} /></label>
            {err && <p className="err small">{err}</p>}
            <div className="form-grid">
              <label className="field">Tỉ lệ<select value={scale} disabled={!w.img} onChange={(e) => { setScale(e.target.value); if (nat) setW((x) => ({ ...x, ...imgBox(nat, e.target.value, x.rot) })); }}><option value="auto">Tự vừa trang</option>{[25, 50, 100, 150, 200].map((s) => <option key={s} value={s}>{s}%</option>)}</select></label>
              <label className="check wm-wash"><input type="checkbox" checked={!!w.wash} disabled={!w.img} onChange={(e) => setW((x) => ({ ...x, wash: e.target.checked }))} /> Làm nhạt ảnh</label>
            </div>
          </>}
          <div className="form-grid">
            <label className="field">Hướng<select value={free ? 'free' : String(w.rot)} onChange={(e) => { if (e.target.value === 'free') setFree(true); else { setFree(false); turn(+e.target.value); } }}>{DIRS.map(([a, l]) => <option key={a} value={a}>{l}</option>)}<option value="free">Góc khác</option></select></label>
            <label className="field">Góc xoay (độ)<input value={ang} inputMode="decimal" onChange={(e) => { setAng(e.target.value); const v = parseFloat(e.target.value.replace(',', '.')); if (Number.isFinite(v)) { setFree(true); const r = normAngle(v); if (w.img) setW((x) => ({ ...x, rot: r, ...(nat && scale === 'auto' ? imgBox(nat, scale, r) : {}) })); else upd({ rot: r }); } }} onBlur={() => setAng(String(w.rot).replace('.', ','))} /></label>
          </div>
        </div>
        <div className="wm-page" style={{ width: p.page.w * k, height: p.page.h * k }}>{ok && <WmLayer w={cur} area={p.area} k={k * 0.75} />}</div>
      </div>
    </Dialog>
  );
}
