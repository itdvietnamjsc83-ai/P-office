/* Hộp thoại Thiết lập trang của Sheet – bố cục và cách vận hành theo Excel (Windows):
   Trang (hướng, co giãn %, vừa n trang rộng × m trang cao, khổ giấy, số trang đầu),
   Lề (sơ đồ trang với Trên/Đầu trang/Trái/Phải/Dưới/Chân trang, căn giữa trang),
   Đầu trang/Chân trang (khung xem trước, danh sách mẫu, hộp thoại tùy chỉnh trái/giữa/phải, chẵn lẻ khác, trang đầu khác,
   co giãn theo tài liệu, căn theo lề trang), Trang tính (vùng in, tiêu đề in, lưới, đen trắng, nháp, tiêu đề hàng cột,
   ghi chú, ô lỗi, thứ tự trang). Nút In… và Xem trước khi in áp dụng thiết lập rồi mở Tệp › In. */
import { raw } from '../../i18n/raw';
import { useEffect, useRef, useState } from 'react';
import { ColorField } from '../../shell/colors';
import { CalendarDays, Check, Clock, Eye, FileSpreadsheet, FileText, Files, FolderOpen, Hash, ImagePlus, Printer, SquareDashedMousePointer, Type } from 'lucide-react';
import { Dialog } from '../../shell/ui';
import { hfHtml, splitHf } from '../../shell/print';
import { HF_PIC, HfPicDialog, dropHfPic, hasHfPic, hfPicId, hfPicThumb, pageInner, pickHfPic, usedHfPics } from './hf-pic';
import { useFontList } from '../../shell/fonts';
import { addr, colName } from '../formula';
import { PAPER_MM, scaleOf, type Setup } from './model';

export type SetupTab = 'page' | 'margins' | 'hf' | 'sheet';
type PickField = 'printArea' | 'titleRows' | 'titleCols';
const PICK_LABEL: Record<PickField, string> = { printArea: 'Vùng in', titleRows: 'Hàng lặp lại ở đầu mỗi trang', titleCols: 'Cột lặp lại bên trái mỗi trang' };
const PICK_HINT: Record<PickField, string> = { printArea: 'Kéo chọn các ô cần in', titleRows: 'Bấm hoặc kéo trên số hàng (hay ô bất kỳ của các hàng đó)', titleCols: 'Bấm hoặc kéo trên tên cột (hay ô bất kỳ của các cột đó)' };
const PAPER_NAME: Record<string, string> = { A4: 'A4 (21 × 29,7 cm)', A3: 'A3 (29,7 × 42 cm)', A5: 'A5 (14,8 × 21 cm)', Letter: 'Letter (21,59 × 27,94 cm)' };

/* ---------- đầu/chân trang: mẫu có sẵn như danh sách của Excel ---------- */
export const HF_PRESETS = [
  '',
  'Trang &[Page]',
  'Trang &[Page] / &[Pages]',
  '&[Tab]',
  '&LLưu hành nội bộ&C&[Date]&RTrang &[Page]',
  '&[File]',
  '&[Path]&[File]',
  'Trang &[Page], &[Tab]',
  'Trang &[Page], &[File]',
  '&[File], Trang &[Page]',
  '&[Tab], Trang &[Page]',
  '&L&[Tab]&CLưu hành nội bộ&RTrang &[Page]',
  '&L&[File]&CTrang &[Page]&R&[Date]',
];
/** Ghép ba phần trái/giữa/phải thành chuỗi mã Excel (chỉ có phần giữa thì không cần &C) */
export function joinHf([l, c, r]: [string, string, string]): string {
  if (!l && !r) return c;
  return `${l ? '&L' + l : ''}${c ? '&C' + c : ''}${r ? '&R' + r : ''}`;
}
/** Chữ "&" người dùng gõ trong một phần (vd. R&D, A&C) ghi thành "&&" để không bị hiểu là mã trường/mã phần như Excel;
    giữ nguyên mã định dạng (&B, &"Phông", &12, &K…) và mã trường dạng &[Page]… */
export function escHfText(s: string): string {
  return s.replace(/&&|&\[[^\]]+\]|&"[^"]*"|&\d+|&K(?:[0-9A-Fa-f]{6}|\d\d[+-]\d{3})|&[BIUESXYOHG]|&/g, (m) => (m === '&' ? '&&' : m));
}
/** Nhãn một mục trong danh sách mẫu: các phần nối bằng dấu phẩy, trường thay bằng giá trị mẫu (Trang 1 / ?) */
export function presetLabel(s: string, tab: string, file: string): string {
  if (!s) return '(không có)';
  const d = new Date();
  const date = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
  const f = (t: string) => t.replace(/&&/g, '\u0001').replace(/&\[Page\]/gi, '1').replace(/&\[Pages\]/gi, '?').replace(/&\[Tab\]/gi, tab).replace(/&\[File\]/gi, file).replace(/&\[Path\]/gi, '')
    .replace(/&\[Date\]/gi, date).replace(/&\[Time\]/gi, `${d.getHours()}:${String(d.getMinutes()).padStart(2, '0')}`)
    .replace(/&\[(Ảnh|Picture)\]/gi, '').replace(/&"[^"]*"|&\d+|&K(?:[0-9A-Fa-f]{6}|\d\d[+-]\d{3})|&[BIUESXYOHG]/g, '').replace(/\u0001/g, '&').trim();
  return splitHf(s).map(f).filter(Boolean).join(', ') || '(không có)';
}

function HfBox({ text, tab, file, label, s, k }: { text: string; tab: string; file: string; label: string; s: Setup; k: 'header' | 'footer' }) {
  const v = { page: 1, pages: 1, tab, file };
  const [l, c, r] = splitHf(text);
  return (
    <div className="ps-hfbox" aria-label={label}>
      <span dangerouslySetInnerHTML={{ __html: hfHtml(l, { ...v, pic: hfPicThumb(s.hfPics?.[hfPicId(k, 0)]) }) }} />
      <span dangerouslySetInnerHTML={{ __html: hfHtml(c, { ...v, pic: hfPicThumb(s.hfPics?.[hfPicId(k, 1)]) }) }} />
      <span dangerouslySetInnerHTML={{ __html: hfHtml(r, { ...v, pic: hfPicThumb(s.hfPics?.[hfPicId(k, 2)]) }) }} />
    </div>
  );
}

/* ---------- hình minh họa ---------- */
function OrientSvg({ o }: { o: 'portrait' | 'landscape' }) {
  const w = o === 'portrait' ? 24 : 32, h = o === 'portrait' ? 32 : 24;
  return (
    <svg width={34} height={34} viewBox="0 0 34 34" aria-hidden>
      <rect x={(34 - w) / 2} y={(34 - h) / 2} width={w} height={h} fill="var(--bg, #fff)" stroke="#8b95a1" strokeWidth={0.8} />
      <text x={17} y={22} fontSize={13} textAnchor="middle" fill="var(--acc)" fontWeight={600}>A</text>
    </svg>
  );
}
type MField = 'top' | 'right' | 'bottom' | 'left' | 'header' | 'footer';
/** Sơ đồ trang ở thẻ Lề: đường của ô đang nhập được tô màu như Excel; khối ô dời giữa trang khi bật căn giữa */
function MarginSvg({ focus, s }: { focus: MField | null; s: Setup }) {
  const land = s.orient === 'landscape';
  const W = land ? 150 : 112, H = land ? 112 : 150, x0 = (160 - W) / 2, y0 = (160 - H) / 2;
  const L = x0 + 16, R = x0 + W - 16, T = y0 + 22, B = y0 + H - 22, HY = y0 + 11, FY = y0 + H - 11;
  const line = (k: MField, d: string) => <path key={k} d={d} stroke={focus === k ? 'var(--acc)' : '#b6bec8'} strokeWidth={focus === k ? 1.6 : 0.7} strokeDasharray={focus === k ? undefined : '3 2'} />;
  const bw = 44, bh = 36;
  const bx = s.centerH ? (L + R - bw) / 2 : L + 2, by = s.centerV ? (T + B - bh) / 2 : T + 2;
  return (
    <svg width={160} height={160} viewBox="0 0 160 160" aria-hidden className="ps-msvg">
      <rect x={x0} y={y0} width={W} height={H} fill="var(--bg, #fff)" stroke="#8b95a1" strokeWidth={0.9} />
      {line('header', `M${x0 + 4} ${HY}H${x0 + W - 4}`)}
      {line('footer', `M${x0 + 4} ${FY}H${x0 + W - 4}`)}
      {line('top', `M${x0} ${T}H${x0 + W}`)}
      {line('bottom', `M${x0} ${B}H${x0 + W}`)}
      {line('left', `M${L} ${y0}V${y0 + H}`)}
      {line('right', `M${R} ${y0}V${y0 + H}`)}
      <g stroke="#9aa5b1" strokeWidth={0.5} fill="none">
        <rect x={bx} y={by} width={bw} height={bh} />
        {[1, 2, 3].map((i) => <path key={'c' + i} d={`M${bx + (bw / 4) * i} ${by}v${bh}`} />)}
        {[1, 2, 3, 4, 5].map((i) => <path key={'r' + i} d={`M${bx} ${by + (bh / 6) * i}h${bw}`} />)}
      </g>
    </svg>
  );
}
/** Hình minh họa thứ tự trang (như Excel): 4 trang 2×2, mũi tên theo thứ tự đánh số */
function PageOrderSvg({ order }: { order: 'downThenOver' | 'overThenDown' }) {
  const pos = order === 'downThenOver' ? [[0, 0], [0, 1], [1, 0], [1, 1]] : [[0, 0], [1, 0], [0, 1], [1, 1]];
  const at = (k: number) => ({ x: 6 + pos[k][0] * 34, y: 4 + pos[k][1] * 30 });
  const mid = (k: number) => { const q = at(k); return [q.x + 12, q.y + 8] as const; };
  const path = [0, 1, 2, 3].map((k, i) => `${i ? 'L' : 'M'}${mid(k)[0]} ${mid(k)[1]}`).join(' ');
  return (
    <svg width={76} height={64} viewBox="0 0 76 64" aria-hidden>
      {[0, 1, 2, 3].map((k) => { const q = at(k); return (
        <g key={k}>
          <path d={`M${q.x} ${q.y}h17l7 7v17h-24z`} fill="var(--bg, #fff)" stroke="#8b95a1" strokeWidth={0.8} />
          <path d={`M${q.x + 17} ${q.y}v7h7`} fill="none" stroke="#8b95a1" strokeWidth={0.8} />
          <text x={q.x + 12} y={q.y + 21} fontSize={8.5} textAnchor="middle" fill="currentColor">{k + 1}</text>
        </g>
      ); })}
      <path d={path} fill="none" stroke="var(--acc)" strokeWidth={1} strokeDasharray="2.5 1.5" markerEnd="url(#po-ar)" opacity={0.85} />
      <defs><marker id="po-ar" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto"><path d="M0 1 L9 5 L0 9" fill="none" stroke="var(--acc)" strokeWidth={1.4} /></marker></defs>
    </svg>
  );
}

/** Đưa cách ghi co giãn cũ (fitSheet/fitCols/fitRows/none) về dạng Excel: tỉ lệ % hoặc vừa w × h trang, giữ cả hai giá trị */
function normScale(v: Setup): Setup {
  const sc = scaleOf(v);
  return sc.kind === 'fit' ? { ...v, scale: 'fit', fitW: sc.w, fitH: sc.h, pct: v.pct ?? 100 } : { ...v, scale: 'pct', pct: sc.pct, fitW: v.fitW ?? 1, fitH: v.fitH ?? 1 };
}
const num = (x: string, lo: number, hi: number) => { const n = parseFloat(x.replace(',', '.')); return isNaN(n) ? lo : Math.max(lo, Math.min(hi, n)); };

export function SetupDialog(p: {
  value: Setup; count: number; names: string[]; sel: string; tab?: SetupTab; sheetName: string; file: string;
  onClose: () => void; onApply: (s: Setup) => void; onPreview: (s: Setup) => void;
}) {
  const [s, setS] = useState(() => normScale(p.value));
  const up = (patch: Partial<Setup>) => setS((x) => ({ ...x, ...patch }));
  const [tab, setTab] = useState<SetupTab>(p.tab ?? 'page');
  const [mf, setMf] = useState<MField | null>(null);
  const [custom, setCustom] = useState<null | 'header' | 'footer'>(null);
  /* Chọn vùng trên trang tính như nút thu gọn hộp thoại của Excel: hộp thoại thu thành thanh nhỏ, bấm/kéo trên lưới để điền */
  const [pick, setPick] = useState<PickField | null>(null);
  const pickStart = useRef('');
  useEffect(() => {
    if (!pick || p.sel === pickStart.current) return;
    const [r0, c0, r1, c1] = p.sel.split(',').map(Number);
    const v = pick === 'titleRows' ? `$${r0 + 1}:$${r1 + 1}` : pick === 'titleCols' ? `$${colName(c0)}:$${colName(c1)}` : r0 === r1 && c0 === c1 ? addr(r0, c0) : `${addr(r0, c0)}:${addr(r1, c1)}`;
    setS((x) => ({ ...x, [pick]: v }));
  }, [p.sel, pick]);
  useEffect(() => {
    if (!pick) return;
    const k = (e: KeyboardEvent) => { if (e.key === 'Escape' || e.key === 'Enter') { e.preventDefault(); e.stopPropagation(); setPick(null); } };
    window.addEventListener('keydown', k, true);
    return () => window.removeEventListener('keydown', k, true);
  }, [pick]);
  const startPick = (f: PickField) => { pickStart.current = p.sel; setPick(f); };
  const refField = (f: PickField, placeholder: string) => (
    <label className="field ref-field">{PICK_LABEL[f]}
      <span className="ref-in">
        <input value={s[f] ?? ''} placeholder={placeholder} onChange={(e) => up({ [f]: e.target.value })} />
        <button type="button" className="icon-btn" title="Chọn trên trang tính (hộp thoại thu nhỏ lại; bấm Xong hoặc Enter để quay về)" onClick={() => startPick(f)}><SquareDashedMousePointer size={16} strokeWidth={1.4} /></button>
      </span>
    </label>
  );
  if (pick) return (
    <div className="pick-bar" role="dialog" aria-label={PICK_LABEL[pick]}>
      <SquareDashedMousePointer size={16} strokeWidth={1.4} />
      <b>{PICK_LABEL[pick]}</b>
      <input value={s[pick] ?? ''} onChange={(e) => up({ [pick]: e.target.value })} />
      <span className="muted">{PICK_HINT[pick]}</span>
      <button className="btn primary" onClick={() => setPick(null)}><Check size={14} /> Xong</button>
    </div>
  );

  const hm = s.hfMargins ?? [0.76, 0.76];
  const mInput = (k: MField, label: string) => {
    const i = { top: 0, right: 1, bottom: 2, left: 3 } as Record<string, number>;
    const val = k === 'header' ? hm[0] : k === 'footer' ? hm[1] : s.margins[i[k]];
    const set = (v: number) => {
      if (k === 'header') up({ hfMargins: [v, hm[1]] }); else if (k === 'footer') up({ hfMargins: [hm[0], v] });
      else up({ margins: s.margins.map((x, j) => (j === i[k] ? v : x)) as Setup['margins'] });
    };
    return (
      <label className={'field ps-m-' + k}>{label}
        <input type="number" step={0.1} min={0} max={20} value={val} aria-label={`Lề ${label}`} onFocus={() => setMf(k)} onBlur={() => setMf(null)} onChange={(e) => set(num(e.target.value, 0, 20))} />
      </label>
    );
  };
  const presetSel = (k: 'header' | 'footer') => {
    const cur = s[k];
    const list = HF_PRESETS.includes(cur) ? HF_PRESETS : [HF_PRESETS[0], cur, ...HF_PRESETS.slice(1)];
    const label = k === 'header' ? 'Đầu trang' : 'Chân trang';
    return (
      <label className="field">{label}:
        <select aria-label={label} value={cur} onChange={(e) => {
          const v = e.target.value;
          // như Excel: chọn mẫu thì áp dụng cho mọi trang (lẻ, chẵn, trang đầu)
          up(k === 'header' ? { header: v, evenHeader: v, firstHeader: v } : { footer: v, evenFooter: v, firstFooter: v });
        }}>
          {list.map((x, i) => <option key={i} value={x}>{presetLabel(x, p.sheetName, p.file)}</option>)}
        </select>
      </label>
    );
  };
  const sc = scaleOf(s);
  const apply = () => p.onApply(s);
  return (
    <>
      <Dialog title="Thiết lập trang" onClose={p.onClose} width={600} footer={<>
        <button className="btn" title="Áp dụng thiết lập rồi mở Tệp › In" onClick={() => p.onPreview(s)}><Printer size={14} strokeWidth={1.4} /> In…</button>
        <button className="btn" title="Áp dụng thiết lập rồi xem trước khi in" onClick={() => p.onPreview(s)}><Eye size={14} strokeWidth={1.4} /> Xem trước khi in</button>
        <span style={{ flex: 1 }} />
        <button className="btn primary" onClick={apply}>OK</button>
        <button className="btn" onClick={p.onClose}>Hủy</button>
      </>}>
        {p.count > 1 && <div className="group-note">Áp dụng cho {p.count} trang tính đang chọn: {raw(p.names.join(', '))}</div>}
        <div className="seg ps-tabs" role="tablist">
          {([['page', 'Trang'], ['margins', 'Lề'], ['hf', 'Đầu trang/Chân trang'], ['sheet', 'Trang tính']] as const).map(([k, l]) => <button key={k} role="tab" aria-selected={tab === k} className={tab === k ? 'on' : ''} onClick={() => setTab(k)}>{l}</button>)}
        </div>
        {tab === 'page' && (
          <div className="psx-page">
            <fieldset className="ps-sec"><legend>Hướng</legend>
              <div className="ps-orient">
                {(['portrait', 'landscape'] as const).map((o) => (
                  <label key={o} className="ps-radio"><OrientSvg o={o} /><input type="radio" name="ps-orient" checked={s.orient === o} onChange={() => up({ orient: o })} /> {o === 'portrait' ? 'Dọc' : 'Ngang'}</label>
                ))}
              </div>
            </fieldset>
            <fieldset className="ps-sec"><legend>Co giãn</legend>
              <div className="ps-row">
                <label className="ps-radio"><input type="radio" name="ps-scale" checked={sc.kind === 'pct'} onChange={() => up({ scale: 'pct' })} /> Điều chỉnh tới:</label>
                <input className="ps-num" type="number" min={10} max={400} step={5} aria-label="Tỉ lệ in (%)" value={s.pct ?? 100} disabled={sc.kind !== 'pct'} onChange={(e) => up({ pct: Math.round(num(e.target.value, 10, 400)) })} />
                <span>% kích thước thường</span>
              </div>
              <div className="ps-row">
                <label className="ps-radio"><input type="radio" name="ps-scale" checked={sc.kind === 'fit'} onChange={() => up({ scale: 'fit' })} /> Vừa:</label>
                <input className="ps-num" type="number" min={0} max={999} aria-label="Số trang chiều rộng" placeholder="tự động" value={s.fitW || ''} disabled={sc.kind !== 'fit'} onChange={(e) => up({ fitW: e.target.value === '' ? 0 : Math.round(num(e.target.value, 0, 999)) })} />
                <span>trang rộng ×</span>
                <input className="ps-num" type="number" min={0} max={999} aria-label="Số trang chiều cao" placeholder="tự động" value={s.fitH || ''} disabled={sc.kind !== 'fit'} onChange={(e) => up({ fitH: e.target.value === '' ? 0 : Math.round(num(e.target.value, 0, 999)) })} />
                <span>trang cao</span>
              </div>
              <div className="muted ps-note">Để trống một ô để số trang theo chiều đó tự động.</div>
            </fieldset>
            <div className="form-grid">
              <label className="field">Khổ giấy<select value={s.paper} onChange={(e) => up({ paper: e.target.value as Setup['paper'] })}>{Object.keys(PAPER_MM).map((k) => <option key={k} value={k}>{PAPER_NAME[k] ?? k}</option>)}</select></label>
              <label className="field">Số trang đầu tiên<input value={s.firstPage} placeholder="Tự động" onFocus={(e) => e.target.select()} onChange={(e) => up({ firstPage: e.target.value })} onBlur={(e) => { const v = e.target.value.trim(); if (!v || isNaN(+v)) up({ firstPage: 'Tự động' }); }} /></label>
            </div>
          </div>
        )}
        {tab === 'margins' && (
          <>
            <div className="ps-margins">
              <span />{mInput('top', 'Trên (cm)')}{mInput('header', 'Đầu trang (cm)')}
              {mInput('left', 'Trái (cm)')}<MarginSvg focus={mf} s={s} />{mInput('right', 'Phải (cm)')}
              <span />{mInput('bottom', 'Dưới (cm)')}{mInput('footer', 'Chân trang (cm)')}
            </div>
            <fieldset className="ps-sec"><legend>Căn giữa trang</legend>
              <div className="ps-orient">
                <label className="check"><input type="checkbox" checked={s.centerH} onChange={(e) => up({ centerH: e.target.checked })} /> Theo chiều ngang</label>
                <label className="check"><input type="checkbox" checked={s.centerV} onChange={(e) => up({ centerV: e.target.checked })} /> Theo chiều dọc</label>
              </div>
            </fieldset>
          </>
        )}
        {tab === 'hf' && (
          <div className="ps-hf">
            <HfBox text={s.header} tab={p.sheetName} file={p.file} label="Xem trước đầu trang" s={s} k="header" />
            {presetSel('header')}
            <div className="ps-hf-btns">
              <button className="btn" onClick={() => setCustom('header')}>Đầu trang tùy chỉnh…</button>
              <button className="btn" onClick={() => setCustom('footer')}>Chân trang tùy chỉnh…</button>
            </div>
            {presetSel('footer')}
            <HfBox text={s.footer} tab={p.sheetName} file={p.file} label="Xem trước chân trang" s={s} k="footer" />
            <div className="ps-checks">
              <label className="check"><input type="checkbox" checked={!!s.hfOddEven} onChange={(e) => up({ hfOddEven: e.target.checked })} /> Trang chẵn và trang lẻ khác nhau</label>
              <label className="check"><input type="checkbox" checked={!!s.hfFirst} onChange={(e) => up({ hfFirst: e.target.checked })} /> Trang đầu tiên khác</label>
              <label className="check"><input type="checkbox" checked={s.hfScale !== false} onChange={(e) => up({ hfScale: e.target.checked })} /> Co giãn theo tài liệu</label>
              <label className="check"><input type="checkbox" checked={s.hfAlign !== false} onChange={(e) => up({ hfAlign: e.target.checked })} /> Căn theo lề trang</label>
            </div>
          </div>
        )}
        {tab === 'sheet' && (
          <>
            <div className="form-grid one">
              {refField('printArea', 'vd: A1:D8 hoặc A1:D8,A20:D30 – để trống: in cả vùng có dữ liệu')}
            </div>
            <div className="setup-sec">In tiêu đề trên mỗi trang</div>
            <div className="form-grid">
              {refField('titleRows', 'vd: $1:$2')}
              {refField('titleCols', 'vd: $A:$A')}
            </div>
            <div className="setup-sec">In</div>
            <div className="ps-print">
              <div className="ps-checks">
                <label className="check"><input type="checkbox" checked={s.gridlines} onChange={(e) => up({ gridlines: e.target.checked })} /> Đường lưới</label>
                <label className="check"><input type="checkbox" checked={!!s.blackWhite} onChange={(e) => up({ blackWhite: e.target.checked })} /> Đen trắng</label>
                <label className="check"><input type="checkbox" checked={!!s.draft} onChange={(e) => up({ draft: e.target.checked })} /> Chất lượng nháp</label>
                <label className="check"><input type="checkbox" checked={s.headings} onChange={(e) => up({ headings: e.target.checked })} /> Tiêu đề hàng và cột</label>
              </div>
              <div>
                <label className="field">Ghi chú<select value={s.comments ?? 'none'} onChange={(e) => up({ comments: e.target.value as Setup['comments'] })}><option value="none">(Không)</option><option value="end">Cuối trang tính</option><option value="asDisplayed">Như hiển thị trên trang tính</option></select></label>
                <label className="field">Ô lỗi in thành<select value={s.errorsAs ?? 'displayed'} onChange={(e) => up({ errorsAs: e.target.value as Setup['errorsAs'] })}><option value="displayed">Như hiển thị</option><option value="blank">&lt;trống&gt;</option><option value="dash">--</option><option value="NA">#N/A</option></select></label>
              </div>
            </div>
            <div className="setup-sec">Thứ tự trang</div>
            <div className="po-order" role="radiogroup" aria-label="Thứ tự trang">
              {([['downThenOver', 'Xuống rồi sang', 'In hết các trang theo chiều dọc rồi mới sang cột trang kế bên'], ['overThenDown', 'Sang rồi xuống', 'In hết các trang theo chiều ngang rồi mới xuống hàng trang dưới']] as const).map(([k, l, t]) => (
                <button type="button" role="radio" aria-checked={(s.pageOrder ?? 'downThenOver') === k} key={k} title={t} className={'po-card' + ((s.pageOrder ?? 'downThenOver') === k ? ' on' : '')} onClick={() => up({ pageOrder: k })}>
                  <PageOrderSvg order={k} /><span>{l}</span>
                </button>
              ))}
            </div>
          </>
        )}
      </Dialog>
      {custom && <CustomHfDialog kind={custom} s={s} sheetName={p.sheetName} file={p.file} onClose={() => setCustom(null)} onApply={(patch) => { up(patch); setCustom(null); }} />}
    </>
  );
}

/* ---------- Đầu trang / Chân trang tùy chỉnh (ba phần trái, giữa, phải như Excel) ---------- */
type HfKey = 'header' | 'evenHeader' | 'firstHeader' | 'footer' | 'evenFooter' | 'firstFooter';
const INSERTS: { code: string; label: string; icon: typeof Hash }[] = [
  { code: '&[Page]', label: 'Chèn số trang', icon: Hash },
  { code: '&[Pages]', label: 'Chèn tổng số trang', icon: Files },
  { code: '&[Date]', label: 'Chèn ngày', icon: CalendarDays },
  { code: '&[Time]', label: 'Chèn giờ', icon: Clock },
  { code: '&[Path]&[File]', label: 'Chèn đường dẫn tệp', icon: FolderOpen },
  { code: '&[File]', label: 'Chèn tên tệp', icon: FileText },
  { code: '&[Tab]', label: 'Chèn tên trang tính', icon: FileSpreadsheet },
];
export function CustomHfDialog(p: { kind: 'header' | 'footer'; s: Setup; sheetName: string; file: string; onClose: () => void; onApply: (patch: Partial<Setup>) => void }) {
  const H = p.kind === 'header';
  const keys: [HfKey, string][] = [[H ? 'header' : 'footer', p.s.hfOddEven ? (H ? 'Đầu trang trang lẻ' : 'Chân trang trang lẻ') : H ? 'Đầu trang' : 'Chân trang']];
  if (p.s.hfOddEven) keys.push([H ? 'evenHeader' : 'evenFooter', H ? 'Đầu trang trang chẵn' : 'Chân trang trang chẵn']);
  if (p.s.hfFirst) keys.push([H ? 'firstHeader' : 'firstFooter', H ? 'Đầu trang trang đầu' : 'Chân trang trang đầu']);
  const [vals, setVals] = useState<Record<string, [string, string, string]>>(() => Object.fromEntries(keys.map(([k]) => [k, splitHf(p.s[k] ?? '')])));
  const [cur, setCur] = useState<HfKey>(keys[0][0]);
  const refs = [useRef<HTMLTextAreaElement>(null), useRef<HTMLTextAreaElement>(null), useRef<HTMLTextAreaElement>(null)];
  const last = useRef<{ i: number; a: number; b: number }>({ i: 0, a: 0, b: 0 });
  const [fmtOpen, setFmtOpen] = useState(false);
  const [pics, setPics] = useState(p.s.hfPics ?? {});
  const [picDlg, setPicDlg] = useState<{ k: HfKey; i: number } | null>(null);
  const [sec, setSec] = useState(0);
  const picHere = hasHfPic(vals[cur][sec]) && pics[hfPicId(cur, sec)] ? { k: cur, i: sec } : null;
  const addPic = async () => {
    const { i } = last.current, k = cur, q = await pickHfPic(pageInner(p.s)); if (!q) return;
    setPics((m) => ({ ...m, [hfPicId(k, i)]: q })); setSec(i);
    if (!hasHfPic(vals[k][i])) insert(HF_PIC);
  };
  const fonts = useFontList();
  const [fmt, setFmt] = useState({ font: '', style: 'Regular', size: '', u: false, s: false, x: false, y: false, color: '#000000', useColor: false });
  const set = (i: number, v: string) => setVals((m) => ({ ...m, [cur]: m[cur].map((x, j) => (j === i ? v : x)) as [string, string, string] }));
  const remember = (i: number) => { const t = refs[i].current; if (t) last.current = { i, a: t.selectionStart, b: t.selectionEnd }; setSec(i); };
  /** Chèn mã tại con trỏ (hoặc bao quanh vùng chữ đang chọn) của phần vừa nhập gần nhất, như các nút của Excel */
  const insert = (before: string, after = '') => {
    const { i, a, b } = last.current;
    const t = vals[cur][i];
    const nv = t.slice(0, a) + before + t.slice(a, b) + after + t.slice(b);
    set(i, nv);
    const pos = b + before.length + after.length;
    last.current = { i, a: pos, b: pos };
    // đặt con trỏ sau mã vừa chèn (chỉ khi người dùng chưa gõ thêm trong lúc chờ vẽ lại)
    requestAnimationFrame(() => { const el = refs[i].current; if (el && el.value === nv) { el.focus(); el.setSelectionRange(pos, pos); } });
  };
  const applyFmt = () => {
    const pre = [fmt.font || fmt.style !== 'Regular' ? `&"${fmt.font || '-'},${fmt.style}"` : '', fmt.size ? `&${Math.round(+fmt.size)}` : '', fmt.u ? '&U' : '', fmt.s ? '&S' : '', fmt.x ? '&X' : '', fmt.y ? '&Y' : '', fmt.useColor ? `&K${fmt.color.slice(1).toUpperCase()}` : ''].join('');
    const post = [fmt.u ? '&U' : '', fmt.s ? '&S' : '', fmt.x ? '&X' : '', fmt.y ? '&Y' : '', fmt.style !== 'Regular' ? '&"-,Regular"' : ''].join('');
    if (pre) insert(pre, last.current.b > last.current.a ? post : '');
    setFmtOpen(false);
  };
  const v = { page: 1, pages: 1, tab: p.sheetName, file: p.file };
  const names = ['Phần bên trái', 'Phần ở giữa', 'Phần bên phải'];
  return (
    <Dialog title={H ? 'Đầu trang' : 'Chân trang'} width={640} onClose={p.onClose} footer={<>
      <button className="btn primary" onClick={() => { const o = Object.fromEntries(keys.map(([k]) => [k, joinHf(vals[k].map(escHfText) as [string, string, string])])) as Partial<Setup>; const u = usedHfPics({ ...p.s, ...o, hfPics: pics }); p.onApply(Object.keys(u).length || p.s.hfPics ? { ...o, hfPics: u } : o); }}>OK</button>
      <button className="btn" onClick={p.onClose}>Hủy</button>
    </>}>
      {keys.length > 1 && (
        <div className="seg" role="tablist">
          {keys.map(([k, l]) => <button key={k} role="tab" aria-selected={cur === k} className={cur === k ? 'on' : ''} onClick={() => setCur(k)}>{l}</button>)}
        </div>
      )}
      <div className="muted hfc-help">
        Định dạng chữ: chọn chữ rồi bấm nút Định dạng chữ. Chèn số trang, ngày, giờ, đường dẫn tệp, tên tệp hoặc tên trang tính: đặt con trỏ vào ô rồi bấm nút tương ứng.
      </div>
      <div className="hfc-tools" role="toolbar" aria-label="Chèn vào đầu/chân trang">
        <button type="button" className="icon-btn" title="Định dạng chữ" aria-label="Định dạng chữ" onMouseDown={(e) => e.preventDefault()} onClick={() => setFmtOpen((o) => !o)}><Type size={16} strokeWidth={1.4} /></button>
        {INSERTS.map((x) => { const I = x.icon; return <button key={x.code} type="button" className="icon-btn" title={x.label} aria-label={x.label} onMouseDown={(e) => e.preventDefault()} onClick={() => insert(x.code)}><I size={16} strokeWidth={1.4} /></button>; })}
        <button type="button" className="icon-btn" title="Chèn ảnh" aria-label="Chèn ảnh" onMouseDown={(e) => e.preventDefault()} onClick={() => void addPic()}><ImagePlus size={16} strokeWidth={1.4} /></button>
        <button type="button" className="btn hfc-pf" disabled={!picHere} onMouseDown={(e) => e.preventDefault()} onClick={() => setPicDlg(picHere)}>Định dạng ảnh…</button>
      </div>
      {fmtOpen && (
        <div className="hfc-fmt" role="group" aria-label="Định dạng chữ">
          <label className="field">Phông chữ<select value={fmt.font} onChange={(e) => setFmt({ ...fmt, font: e.target.value })}><option value="">(giữ phông hiện có)</option>{fonts.map((f) => <option key={f}>{f}</option>)}</select></label>
          <label className="field">Kiểu<select value={fmt.style} onChange={(e) => setFmt({ ...fmt, style: e.target.value })}><option value="Regular">Thường</option><option value="Bold">Đậm</option><option value="Italic">Nghiêng</option><option value="Bold Italic">Đậm nghiêng</option></select></label>
          <label className="field">Cỡ<input type="number" min={1} max={409} value={fmt.size} placeholder="giữ" onChange={(e) => setFmt({ ...fmt, size: e.target.value })} /></label>
          <label className="check"><input type="checkbox" checked={fmt.u} onChange={(e) => setFmt({ ...fmt, u: e.target.checked })} /> Gạch chân</label>
          <label className="check"><input type="checkbox" checked={fmt.s} onChange={(e) => setFmt({ ...fmt, s: e.target.checked })} /> Gạch ngang</label>
          <label className="check"><input type="checkbox" checked={fmt.x} onChange={(e) => setFmt({ ...fmt, x: e.target.checked, y: false })} /> Chỉ số trên</label>
          <label className="check"><input type="checkbox" checked={fmt.y} onChange={(e) => setFmt({ ...fmt, y: e.target.checked, x: false })} /> Chỉ số dưới</label>
          <label className="check"><input type="checkbox" checked={fmt.useColor} onChange={(e) => setFmt({ ...fmt, useColor: e.target.checked })} /> Màu </label> <ColorField label="Màu chữ đầu trang" value={fmt.color} onChange={(c) => setFmt({ ...fmt, color: c, useColor: true })} />
          <button className="btn primary" onMouseDown={(e) => e.preventDefault()} onClick={applyFmt}>Áp dụng</button>
        </div>
      )}
      <div className="hfc-secs">
        {names.map((n, i) => (
          <label key={i} className="field">{n}
            <textarea ref={refs[i]} value={vals[cur][i]} aria-label={n} onChange={(e) => { set(i, e.target.value); last.current = { i, a: e.target.selectionStart, b: e.target.selectionEnd }; }}
              onSelect={() => remember(i)} onKeyUp={() => remember(i)} onMouseUp={() => remember(i)} onFocus={() => remember(i)} />
            <div className="hfc-prev" dangerouslySetInnerHTML={{ __html: hfHtml(vals[cur][i], { ...v, pic: hfPicThumb(pics[hfPicId(cur, i)]) }) || '&nbsp;' }} />
          </label>
        ))}
      </div>
      {picDlg && <HfPicDialog pic={pics[hfPicId(picDlg.k, picDlg.i)]} onClose={() => setPicDlg(null)} onOk={(q) => { setPics((m) => ({ ...m, [hfPicId(picDlg.k, picDlg.i)]: q })); setPicDlg(null); }}
        onRemove={() => { const { k, i } = picDlg; setVals((m) => ({ ...m, [k]: m[k].map((x, j) => (j === i ? dropHfPic(x) : x)) as [string, string, string] })); setPicDlg(null); }} />}
    </Dialog>
  );
}

/* ---------- Bố cục trang › Lề: các lề có sẵn như Excel (cm) ---------- */
export const MARGIN_PRESETS: { name: string; m: [number, number, number, number]; hf: [number, number]; desc: string }[] = [
  { name: 'Thông thường', m: [1.91, 1.78, 1.91, 1.78], hf: [0.76, 0.76], desc: 'Trên 1,91 · Dưới 1,91 · Trái 1,78 · Phải 1,78 · Đầu/chân trang 0,76 cm' },
  { name: 'Rộng', m: [2.54, 2.54, 2.54, 2.54], hf: [1.27, 1.27], desc: 'Trên 2,54 · Dưới 2,54 · Trái 2,54 · Phải 2,54 · Đầu/chân trang 1,27 cm' },
  { name: 'Hẹp', m: [1.91, 0.64, 1.91, 0.64], hf: [0.76, 0.76], desc: 'Trên 1,91 · Dưới 1,91 · Trái 0,64 · Phải 0,64 · Đầu/chân trang 0,76 cm' },
];
/** Biểu tượng trang có khung lề (nét đứt) theo cỡ lề, cho menu Lề */
export function MarginPresetIcon({ m }: { m: [number, number, number, number] }) {
  const k = 2.2;
  return (
    <svg width={28} height={34} viewBox="0 0 28 34" aria-hidden>
      <rect x={1} y={1} width={26} height={32} fill="var(--bg, #fff)" stroke="#8b95a1" strokeWidth={0.8} />
      <rect x={1 + m[3] * k} y={1 + m[0] * k} width={26 - (m[1] + m[3]) * k} height={32 - (m[0] + m[2]) * k} fill="none" stroke="var(--acc)" strokeWidth={0.7} strokeDasharray="2 1.2" />
    </svg>
  );
}
