/* Ảnh trong đầu trang, chân trang của Sheet: mỗi phần (trái, giữa, phải) một ảnh, nằm sau ô như ảnh chìm.
   Trong XLSX là mã &G và hình VML (legacyDrawingHF); đậm nhạt ghi bằng gain/blacklevel nên Excel hiện đúng như vậy. */
import { useState } from 'react';
import { Dialog } from '../../shell/ui';
import { splitHf } from '../../shell/print';
import { PAPER_MM, type HfPic, type Setup } from './model';


export const HF_PIC = '&[Ảnh]';
export const hasHfPic = (s: string) => /&\[(Ảnh|Picture)\]|&G/i.test(s.replace(/&&/g, ''));
export const dropHfPic = (s: string) => s.replace(/&\[(Ảnh|Picture)\]|(?<!&)&G/gi, '');
/** bề rộng phần giữa hai lề của trang (pt) */
export const pageInner = (st: Setup) => { const [a, b] = PAPER_MM[st.paper] ?? PAPER_MM.A4; return Math.max(60, ((st.orient === 'landscape' ? b : a) / 25.4) * 72 - ((st.margins[1] + st.margins[3]) * 72) / 2.54); };
export type HfField = 'header' | 'footer' | 'evenHeader' | 'evenFooter' | 'firstHeader' | 'firstFooter';
/** tên hình VML của Excel cho một phần: LH, CH, RH, LF… thêm EVEN, FIRST */
export const hfPicId = (key: HfField, sec: number) => 'LCR'[sec] + (/header/i.test(key) ? 'H' : 'F') + (key.startsWith('even') ? 'EVEN' : key.startsWith('first') ? 'FIRST' : '');
export const HF_FIELDS: HfField[] = ['header', 'footer', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'];
/** các ảnh đang thật sự được dùng (phần có mã &[Ảnh]) */
export const usedHfPics = (st: Setup): Record<string, HfPic> => {
  const o: Record<string, HfPic> = {}; if (!st.hfPics) return o;
  for (const k of HF_FIELDS) splitHf(st[k] ?? '').forEach((t, i) => { const id = hfPicId(k, i), p = st.hfPics![id]; if (p && hasHfPic(t)) o[id] = p; });
  return o;
};
export const hfPicSig = (o: Record<string, HfPic>) => Object.keys(o).sort().map((k) => { const p = o[k]; return [k, p.src.length, p.src.slice(-60), p.w, p.h, p.op ?? 100, p.mode ?? ''].join(':'); }).join('|');
const css = (p: HfPic) => `opacity:${(p.op ?? 100) / 100}` + (p.mode === 'gray' ? ';filter:grayscale(1)' : p.mode === 'bw' ? ';filter:grayscale(1) contrast(30)' : '');
/** lớp ảnh của một trang, nằm dưới ô (đặt trong .po-sheet) */
export function hfPicLayer(st: Setup, key: HfField, scale: number, dist: number): string {
  if (!st.hfPics) return '';
  const H = /header/i.test(key), side = st.hfAlign === false ? 'left:1.8cm;right:1.8cm' : 'left:var(--ml);right:var(--mr)';
  return splitHf(st[key] ?? '').map((t, i) => {
    const p = st.hfPics![hfPicId(key, i)]; if (!p?.src || !hasHfPic(t)) return '';
    return `<div class="po-hfp" style="${side};${H ? 'top' : 'bottom'}:${dist}cm;justify-content:${['flex-start', 'center', 'flex-end'][i]}"><img src="${p.src}" alt="" style="width:${(p.w * scale).toFixed(2)}pt;height:${(p.h * scale).toFixed(2)}pt;${css(p)}"></div>`;
  }).join('');
}
/** ảnh thu nhỏ trong ô xem trước của hộp thoại */
export const hfPicThumb = (p?: HfPic) => (p?.src ? `<img class="hfp-th" src="${p.src}" alt="" style="${css(p)}">` : '');

/** Chọn ảnh trên máy; ảnh Excel cũ không đọc được (webp, svg…) đổi sang PNG */
export const pickHfPic = (maxPt: number) => new Promise<HfPic | null>((res) => {
  const i = document.createElement('input'); i.type = 'file'; i.accept = 'image/*';
  i.oncancel = () => res(null);
  i.onchange = () => {
    const f = i.files?.[0]; if (!f) return res(null);
    const r = new FileReader(); r.onerror = () => res(null);
    r.onload = () => {
      const im = new Image(); im.onerror = () => res(null);
      im.onload = () => {
        let src = String(r.result); const nw = im.naturalWidth || 300, nh = im.naturalHeight || 150;
        if (!/^data:image\/(png|jpeg|gif);/.test(src)) { const c = document.createElement('canvas'); c.width = nw; c.height = nh; c.getContext('2d')!.drawImage(im, 0, 0, nw, nh); src = c.toDataURL('image/png'); }
        const w = nw * 0.75, h = nh * 0.75, k = Math.min(1, maxPt / w);
        res({ src, name: f.name.replace(/\.[^.]+$/, ''), nw: w, nh: h, w: +(w * k).toFixed(2), h: +(h * k).toFixed(2) });
      };
      im.src = String(r.result);
    };
    r.readAsDataURL(f);
  };
  i.click();
});

/** Hộp Định dạng ảnh: cỡ theo cm hoặc %, màu, đậm nhạt */
export function HfPicDialog(p: { pic: HfPic; onOk: (x: HfPic) => void; onRemove: () => void; onClose: () => void }) {
  const [q, setQ] = useState(p.pic), [lock, setLock] = useState(true), [raw, setRaw] = useState<Record<string, string>>({});
  const cm = (pt: number) => (pt * 2.54 / 72).toFixed(2).replace('.', ',');
  const size = (w: number, h: number, by: 'w' | 'h') => { const r = q.w / q.h; const nw = lock && by === 'h' ? h * r : w, nh = lock && by === 'w' ? w / r : h; if (nw >= 1 && nh >= 1 && nw < 4000 && nh < 4000) setQ({ ...q, w: +nw.toFixed(2), h: +nh.toFixed(2) }); };
  const num = (id: string, label: string, shown: string, unit: string, put: (n: number) => void) => (
    <label className="field">{label}<span className="hfp-n"><input inputMode="decimal" aria-label={label} value={raw[id] ?? shown} onChange={(e) => { setRaw({ [id]: e.target.value }); const n = parseFloat(e.target.value.replace(',', '.')); if (n > 0) put(n); }} onBlur={() => setRaw({})} /> {unit}</span></label>);
  const op = q.op ?? 100;
  return (
    <Dialog title="Định dạng ảnh" width={360} onClose={p.onClose} footer={<>
      <button className="btn" onClick={p.onRemove}>Bỏ ảnh</button>
      <button className="btn" onClick={() => { setRaw({}); setQ({ src: q.src, name: q.name, nw: q.nw, nh: q.nh, w: q.nw, h: q.nh }); }}>Đặt lại</button>
      <button className="btn primary" onClick={() => p.onOk(q)}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="hfp-dlg">
        <div className="hfp-prev" dangerouslySetInnerHTML={{ __html: hfPicThumb(q) }} />
        <div className="hfp-grid">
          {num('h', 'Cao', cm(q.h), 'cm', (n) => size(q.w, n * 72 / 2.54, 'h'))}
          {num('w', 'Rộng', cm(q.w), 'cm', (n) => size(n * 72 / 2.54, q.h, 'w'))}
          {num('ph', 'Tỉ lệ cao', String(Math.round(q.h / q.nh * 100)), '%', (n) => size(q.w, q.nh * n / 100, 'h'))}
          {num('pw', 'Tỉ lệ rộng', String(Math.round(q.w / q.nw * 100)), '%', (n) => size(q.nw * n / 100, q.h, 'w'))}
        </div>
        <label className="check"><input type="checkbox" checked={lock} onChange={(e) => setLock(e.target.checked)} /> Giữ tỉ lệ ảnh</label>
        <label className="field">Màu
          <select value={q.mode ?? 'auto'} onChange={(e) => { const v = e.target.value; const { mode: _m, ...r } = q; void _m; setQ(v === 'auto' ? r : { ...r, mode: v as 'gray' | 'bw' }); }}>
            <option value="auto">Tự động</option><option value="gray">Thang độ xám</option><option value="bw">Đen trắng</option>
          </select></label>
        <label className="field"><span>Đậm nhạt: {op}%</span>
          <input type="range" min={5} max={100} step={5} value={op} aria-label="Đậm nhạt" onChange={(e) => { const v = +e.target.value, { op: _o, ...r } = q; void _o; setQ(v >= 100 ? r : { ...r, op: v }); }} /></label>
        <p className="muted small">Ảnh nằm sau ô. Giảm Đậm nhạt còn khoảng 30% để làm ảnh chìm.</p>
      </div>
    </Dialog>);
}

/* ---------- VML của Excel ---------- */
const f16 = (s?: string | null) => (s ? (s.endsWith('f') ? parseFloat(s) / 65536 : parseFloat(s)) : NaN);
/** hình trong VML đầu, chân trang → id, quan hệ ảnh, cỡ, màu, đậm nhạt */
export function readHfVml(xml: string): (Omit<HfPic, 'src' | 'nw' | 'nh'> & { id: string; rid: string })[] {
  const out: ReturnType<typeof readHfVml> = [];
  for (const m of xml.matchAll(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
    const a = (t: string, n: string) => new RegExp(`(?:^|\\s)${n}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(t)?.slice(1).find((x) => x !== undefined);
    const id = a(m[1], 'id')?.toUpperCase() ?? '', im = /<v:imagedata\b([^>]*)>/.exec(m[2])?.[1]; if (!/^[LCR][HF](EVEN|FIRST)?$/.test(id) || !im) continue;
    const st = a(m[1], 'style') ?? '', len = (n: string) => { const q = new RegExp(`(?:^|;)\\s*${n}\\s*:\\s*([\\d.]+)(pt|in|cm|mm|px)?`).exec(st); return q ? +q[1] * ({ pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, px: 0.75 }[q[2] ?? 'px'] ?? 1) : 0; };
    const gain = f16(a(im, 'gain')), on = (n: string) => /^(t|true|1)$/.test(a(im, n) ?? '');
    out.push({ id, rid: a(im, 'o:relid') ?? a(im, 'r:id') ?? '', name: a(im, 'o:title') ?? 'Ảnh', w: len('width'), h: len('height'), ...(gain > 0 && gain < 0.995 ? { op: Math.round(gain * 100) } : {}), ...(on('bilevel') ? { mode: 'bw' as const } : on('grayscale') ? { mode: 'gray' as const } : {}) });
  }
  return out;
}
const escA = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export function writeHfVml(pics: Record<string, HfPic>, ridOf: (id: string) => string): string {
  const s = Object.entries(pics).map(([id, p], i) => {
    const op = (p.op ?? 100) / 100, fade = op < 1 ? ` gain="${Math.round(op * 65536)}f" blacklevel="${Math.round((1 - op) * 32768)}f"` : '';
    return `<v:shape id="${id}" o:spid="_x0000_s${3073 + i}" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:${p.w}pt;height:${p.h}pt;z-index:${i + 1}"><v:imagedata o:relid="${ridOf(id)}" o:title="${escA(p.name ?? 'Ảnh')}"${fade}${p.mode === 'gray' ? ' grayscale="t"' : p.mode === 'bw' ? ' grayscale="t" bilevel="t"' : ''}/><o:lock v:ext="edit" rotation="t"/></v:shape>`;
  }).join('');
  return `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="3"/></o:shapelayout><v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>${s}</xml>`;
}
