import { useState } from 'react';
import { createRoot } from 'react-dom/client';
import { ChevronDown, createLucideIcon, Palette } from 'lucide-react';
import { useMenu, type MenuItem } from './Menu';
import { Dialog } from './ui';

/* Bảng màu dùng chung cho cả ba ứng dụng, một kiểu ở mọi chỗ chọn màu: dòng Tự động/Không màu, Màu chủ đề (10 cột, 5 sắc độ như Office), Màu chuẩn, Màu gần đây
   và "Chọn thêm màu…" mở hộp Màu sắc (thẻ Chuẩn: bảng tổ ong; thẻ Tùy chỉnh: ma trận màu, R G B, mã màu). Tên màu tiếng Việt hiện khi rê chuột. */
const STD: [string, string][] = [
  ['#C00000', 'Đỏ sẫm'], ['#FF0000', 'Đỏ'], ['#FFC000', 'Cam vàng'], ['#FFFF00', 'Vàng'], ['#92D050', 'Xanh lá nhạt'],
  ['#00B050', 'Xanh lá'], ['#00B0F0', 'Xanh da trời'], ['#0070C0', 'Xanh dương'], ['#002060', 'Xanh đậm'], ['#7030A0', 'Tím'],
];
const BASE: [string, string][] = [['#FFFFFF', 'Trắng'], ['#000000', 'Đen'], ['#E8E8E8', 'Xám nhạt'], ['#0E2841', 'Xanh đen']];
/** sáu màu nhấn của chủ đề Office hiện nay (tệp có chủ đề riêng thì dùng màu của tệp) */
const ACCENTS: [string, string][] = [['#156082', 'Xanh lam đậm'], ['#E97132', 'Cam'], ['#196B24', 'Xanh lục'], ['#0F9ED5', 'Xanh lam'], ['#A02B93', 'Tím đỏ'], ['#4EA72E', 'Xanh lá']];
const rgbOf = (hex: string) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));
const hexOf = (v: number[]) => '#' + v.map((x) => Math.max(0, Math.min(255, Math.round(x))).toString(16).padStart(2, '0')).join('').toUpperCase();
function mix(hex: string, to: string, t: number) { const a = rgbOf(hex), b = rgbOf(to); return hexOf(a.map((x, i) => x + (b[i] - x) * t)); }
/** h 0–360, s và l 0–1 */
export function hslHex(h: number, s: number, l: number) {
  const f = (n: number) => { const k = (n + h / 30) % 12; return 255 * (l - s * Math.min(l, 1 - l) * Math.max(-1, Math.min(k - 3, 9 - k, 1))); };
  return hexOf([f(0), f(8), f(4)]);
}
export function hexHsl(hex: string): [number, number, number] {
  const [r, g, b] = rgbOf(hex).map((x) => x / 255), mx = Math.max(r, g, b), mn = Math.min(r, g, b), d = mx - mn, l = (mx + mn) / 2;
  if (!d) return [0, 0, l];
  const h = mx === r ? ((g - b) / d + 6) % 6 : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h * 60, d / (1 - Math.abs(2 * l - 1)), l];
}
/** '#abc', '#AABBCC', 'rgb(…)' → '#AABBCC'; không đọc được thì undefined */
export function normHex(c?: string | null): string | undefined {
  if (!c) return undefined; const v = c.trim();
  const m3 = /^#?([\da-f])([\da-f])([\da-f])$/i.exec(v); if (m3) return ('#' + m3.slice(1).map((x) => x + x).join('')).toUpperCase();
  const m6 = /^#?([\da-f]{6})$/i.exec(v); if (m6) return '#' + m6[1].toUpperCase();
  const m = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)/i.exec(v); return m ? hexOf(m.slice(1, 4).map(Number)) : undefined;
}
/** năm sắc độ của một màu chủ đề, theo đúng luật của Office: màu rất sáng thì tối dần, màu rất tối thì sáng dần, còn lại 3 sáng 2 tối */
function shadesOf(c: string): [string, string][] {
  const l = hexHsl(c)[2], up = (t: number): [string, string] => [mix(c, '#FFFFFF', t), `sáng hơn ${Math.round(t * 100)}%`], dn = (t: number): [string, string] => [mix(c, '#000000', t), `tối hơn ${Math.round(t * 100)}%`];
  if (l >= 0.999) return [0.05, 0.15, 0.25, 0.35, 0.5].map(dn);
  if (l <= 0.001) return [0.5, 0.35, 0.25, 0.15, 0.05].map(up);
  if (l > 0.8) return [0.1, 0.25, 0.5, 0.75, 0.9].map(dn);
  if (l < 0.2) return [0.9, 0.75, 0.5, 0.25, 0.1].map(up);
  return [up(0.8), up(0.6), up(0.4), dn(0.25), dn(0.5)];
}
const RECENT_KEY = 'poffice.recentColors';
const recent = (): string[] => { try { return (JSON.parse(localStorage.getItem(RECENT_KEY) ?? '[]') as string[]).filter((x) => normHex(x)); } catch { return []; } };
const remember = (c: string) => { try { localStorage.setItem(RECENT_KEY, JSON.stringify([c, ...recent().filter((x) => x !== c)].slice(0, 10))); } catch { /* bỏ qua */ } };

/** Biểu tượng chữ A cho nút Màu chữ: không có gạch chân riêng, thanh màu của nút nằm ngay dưới chữ */
export const FontColorIcon = createLucideIcon('FontColor', [['path', { d: 'M5 20 12 4l7 16M7.8 14h8.4', key: 'a' }]]);

/** Mở hộp Màu sắc để chọn màu bất kỳ. */
export function pickCustomColor(apply: (c: string) => void, initial?: string) {
  const host = document.createElement('div'); host.className = 'color-dlg-host';
  // cùng màu nhấn với ứng dụng đang mở (Writer xanh, Sheet lục, Slide đỏ)
  const app = [...document.querySelectorAll('.ribbon')].find((e) => (e as HTMLElement).offsetParent), st = app && getComputedStyle(app); if (st) for (const k of ['--acc', '--soft', '--acc-tx']) { const v = st.getPropertyValue(k); if (v) host.style.setProperty(k, v); }
  document.body.appendChild(host);
  const root = createRoot(host), end = () => { root.unmount(); host.remove(); };
  root.render(<ColorDialog initial={normHex(initial) ?? '#000000'} onClose={() => setTimeout(end)} onOk={(c) => { remember(c); setTimeout(() => { end(); setTimeout(() => apply(c), 20); }); } /* đợi hộp thoại trả tiêu điểm và vùng chọn về trang rồi mới đổi màu */} />);
}

/** Các mục menu bảng màu (dùng với menuCols: 10). none: nhãn của dòng bỏ màu (Tự động, Không màu…), bấm thì apply(''). */
export function colorItems(apply: (c: string) => void, opts: { theme?: string[]; none?: string; current?: string } = {}): MenuItem[] {
  const theme = (opts.theme ?? []).slice(0, 6), cur = normHex(opts.current);
  const cols: [string, string][] = [...BASE, ...ACCENTS.map(([c, n], i): [string, string] => (theme[i] ? [normHex(theme[i]) ?? c, `Màu chủ đề ${i + 1}`] : [c, n]))];
  const it = (c: string, name: string): MenuItem => ({ swatch: c, label: `${name} (${c})`, checked: cur === c, onClick: () => { remember(c); apply(c); } });
  const items: MenuItem[] = [];
  if (opts.none) items.push({ label: opts.none, icon: <span className={'pm-none' + (/tự động|đen/i.test(opts.none) ? ' auto' : '')} />, checked: opts.current === '' || undefined, onClick: () => apply('') });
  items.push({ header: true, label: 'Màu chủ đề' }, ...cols.map(([c, n]) => it(c, n)));
  const sh = cols.map(([c]) => shadesOf(c));
  for (let k = 0; k < 5; k++) cols.forEach(([, n], i) => items.push(it(sh[i][k][0], `${n}, ${sh[i][k][1]}`)));
  items.push({ header: true, label: 'Màu chuẩn' }, ...STD.map(([c, n]) => it(c, n)));
  const rc = recent();
  if (rc.length) items.push({ header: true, label: 'Màu gần đây' }, ...rc.map((c) => it(c, 'Màu đã dùng')));
  items.push({ sep: true }, { label: 'Chọn thêm màu…', icon: <Palette size={15} strokeWidth={1.6} />, onClick: () => pickCustomColor(apply, opts.current) });
  return items;
}

/* ---------- hộp Màu sắc ---------- */
const HEX_R = 6, CELL = 17; // tổ ong 13 hàng: 7, 8, … 13, … 8, 7 ô
/** các ô tổ ong: giữa là trắng, ra ngoài đậm dần; hướng quanh tâm là sắc màu */
const HONEY = (() => {
  const L = [1, 0.92, 0.84, 0.73, 0.6, 0.47, 0.32], out: { x: number; y: number; c: string }[] = [];
  for (let r = -HEX_R; r <= HEX_R; r++) for (let q = Math.max(-HEX_R, -r - HEX_R); q <= Math.min(HEX_R, -r + HEX_R); q++) {
    const x = q + r / 2, y = r * 0.866, d = Math.max(Math.abs(q), Math.abs(r), Math.abs(q + r));
    out.push({ x: x * CELL, y: y * CELL, c: d ? hslHex((210 + (Math.atan2(x, -y) * 180) / Math.PI + 360) % 360, 1, L[d]) : '#FFFFFF' });
  }
  return out;
})();
const GRAYS = Array.from({ length: 15 }, (_, i) => hexOf(Array(3).fill(255 - ((i + 1) * 255) / 16)));
const hexPts = (x: number, y: number, r: number) => Array.from({ length: 6 }, (_, k) => { const a = (Math.PI / 3) * k + Math.PI / 6; return `${(x + r * Math.cos(a)).toFixed(1)},${(y + r * Math.sin(a)).toFixed(1)}`; }).join(' ');
const MW = 232, MH = 176;

export function ColorDialog(p: { initial: string; onClose: () => void; onOk: (c: string) => void }) {
  const [tab, setTab] = useState<'std' | 'custom'>('std');
  const [hsl, setHsl] = useState<[number, number, number]>(() => hexHsl(p.initial));
  const [c, setC] = useState(p.initial), [txt, setTxt] = useState(p.initial);
  /** đổi màu; giữ sắc và độ đậm khi màu thành xám/đen/trắng để dấu trên ma trận không nhảy về góc */
  const put = (v: string) => { setC(v); setTxt(v); const n = hexHsl(v); setHsl((o) => (n[1] === 0 || n[2] <= 0 || n[2] >= 1 ? [o[0], n[2] <= 0 || n[2] >= 1 ? o[1] : 0, n[2]] : n)); };
  const putHsl = (h: [number, number, number]) => { setHsl(h); const v = hslHex(...h); setC(v); setTxt(v); };
  const ok = () => p.onOk(c);
  /** giữ chuột rê trên một khung: gọi f với vị trí 0…1 theo hai chiều */
  const drag = (f: (x: number, y: number) => void) => (e: React.PointerEvent<HTMLElement>) => {
    e.preventDefault(); const el = e.currentTarget; el.setPointerCapture(e.pointerId);
    const at = (ev: { clientX: number; clientY: number }) => { const b = el.getBoundingClientRect(); f(Math.max(0, Math.min(1, (ev.clientX - b.left) / b.width)), Math.max(0, Math.min(1, (ev.clientY - b.top) / b.height))); };
    at(e); const mv = (ev: PointerEvent) => at(ev), up = () => { el.removeEventListener('pointermove', mv); el.removeEventListener('pointerup', up); el.removeEventListener('pointercancel', up); };
    el.addEventListener('pointermove', mv); el.addEventListener('pointerup', up); el.addEventListener('pointercancel', up);
  };
  const cell = (k: string, x: number, y: number, r: number, v: string) => (
    <polygon key={k} points={hexPts(x, y, r)} fill={v} className={v === c ? 'on' : ''} data-c={v} role="button" aria-label={v} onClick={() => put(v)} onDoubleClick={() => p.onOk(v)}><title>{v}</title></polygon>
  );
  const rgb = rgbOf(c), W = (HEX_R * 2 + 1) * CELL + 6, H = HEX_R * 2 * 0.866 * CELL + CELL * 1.3;
  const on = HONEY.find((h) => h.c === c);
  return (
    <Dialog title="Màu sắc" onClose={p.onClose} width={404} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={ok}>Đồng ý</button></>}>
      <div className="cd" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        <div className="seg" role="tablist">
          {([['std', 'Chuẩn'], ['custom', 'Tùy chỉnh']] as const).map(([k, l]) => <button key={k} type="button" role="tab" aria-selected={tab === k} className={tab === k ? 'on' : ''} onClick={() => setTab(k)}>{l}</button>)}
        </div>
        <div className="cd-main">
          {tab === 'std' ? (
            <svg className="cd-honey" width={W} height={H + 62} viewBox={`${-W / 2} ${-H / 2} ${W} ${H + 62}`} aria-label="Bảng màu">
              {HONEY.map((h, i) => cell('h' + i, h.x, h.y, CELL / 1.732, h.c))}
              {on && <polygon points={hexPts(on.x, on.y, CELL / 1.732)} className="cd-on" />}
              {cell('w', -W / 2 + 22, H / 2 + 28, 17, '#FFFFFF')}
              {GRAYS.map((g, i) => cell('g' + i, (i < 8 ? i - 3.5 : i - 11) * CELL, H / 2 + (i < 8 ? 20 : 20 + 0.866 * CELL), CELL / 1.732, g))}
              {cell('b', W / 2 - 22, H / 2 + 28, 17, '#000000')}
            </svg>
          ) : (
            <div className="cd-custom">
              <div className="cd-row">
                <div className="cd-mat" role="slider" aria-label="Sắc màu và độ đậm" aria-valuenow={Math.round(hsl[0])} style={{ width: MW, height: MH }} onPointerDown={drag((x, y) => putHsl([x * 359.9, 1 - y, hsl[2] <= 0.02 || hsl[2] >= 0.98 ? 0.5 : hsl[2]]))}>
                  <i style={{ left: (hsl[0] / 360) * MW, top: (1 - hsl[1]) * MH }} />
                </div>
                <div className="cd-lum" role="slider" aria-label="Độ sáng" aria-valuenow={Math.round(hsl[2] * 100)} style={{ height: MH, background: `linear-gradient(#fff, ${hslHex(hsl[0], hsl[1], 0.5)}, #000)` }} onPointerDown={drag((_, y) => putHsl([hsl[0], hsl[1], 1 - y]))}><i style={{ top: (1 - hsl[2]) * MH }} /></div>
              </div>
              <div className="cd-nums">
                {(['Đỏ', 'Lục', 'Lam'] as const).map((l, i) => (
                  <label key={l}>{l}:<input type="number" aria-label={l} min={0} max={255} value={rgb[i]} onChange={(e) => { const v = rgb.slice(); v[i] = Math.max(0, Math.min(255, Math.round(+e.target.value || 0))); put(hexOf(v)); }} /></label>
                ))}
                <label>Mã màu:<input aria-label="Mã màu" value={txt} maxLength={7} spellCheck={false} onChange={(e) => { setTxt(e.target.value); const v = /^#?[\da-f]{6}$/i.test(e.target.value.trim()) ? normHex(e.target.value) : undefined; if (v) { put(v); setTxt(e.target.value); } }} onBlur={() => setTxt(c)} /></label>
              </div>
            </div>
          )}
          <div className="cd-prev"><span>Mới</span><i className="cd-new" style={{ background: c }} title={c} /><i style={{ background: p.initial }} title={p.initial} onClick={() => put(p.initial)} /><span>Hiện tại</span></div>
        </div>
      </div>
    </Dialog>
  );
}

/** Nút chọn màu trong hộp thoại: ô màu + mũi tên, mở đúng bảng màu dùng chung */
export function ColorField(p: { value?: string | null; onChange: (c: string) => void; label: string; none?: string; theme?: string[]; disabled?: boolean; className?: string }) {
  const m = useMenu();
  return (
    <>
      <button type="button" className={'color-field' + (p.className ? ' ' + p.className : '')} aria-label={p.label} title={p.label} data-color={normHex(p.value) ?? ''} disabled={p.disabled}
        onClick={(e) => { e.preventDefault(); m.openBelow(e.currentTarget, colorItems(p.onChange, { none: p.none, current: p.value ?? undefined, theme: p.theme }), 10); }}>
        <span className={'cf-sw' + (normHex(p.value) ? '' : ' none')} style={{ background: normHex(p.value) ?? undefined }} />
        {!normHex(p.value) && p.none && <span className="cf-tx">{p.none}</span>}
        <ChevronDown size={12} />
      </button>
      {m.node}
    </>
  );
}
