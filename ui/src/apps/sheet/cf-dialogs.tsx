/* Hộp thoại Định dạng có điều kiện theo Excel (Windows):
   - hộp thoại nhanh (Lớn hơn…, Nằm giữa…, Văn bản có chứa…, 10 mục đầu…) có xem trước trực tiếp trên trang tính
   - Quy tắc định dạng mới / Sửa quy tắc định dạng (6 kiểu quy tắc)
   - Định dạng ô của quy tắc (Phông chữ / Viền / Tô màu)
   - Trình quản lý quy tắc (thứ tự ưu tiên, Áp dụng cho, Dừng nếu đúng)
   cùng các hình xem trước dùng cho menu thư viện (thanh dữ liệu, thang màu, bộ biểu tượng). */
import { useEffect, useRef, useState, type ReactNode } from 'react';
import { ArrowDown, ArrowUp, Check, ChevronDown, Copy, FilePlus2, Pencil, SquareDashedMousePointer, Trash2 } from 'lucide-react';
import { Dialog } from '../../shell/ui';
import { useMenu, type MenuItem } from '../../shell/Menu';
import { colorItems } from '../../shell/colors';
import type { CF, CfFmt, CfVo, Rect } from './model';
import { BAR_COLORS, CF_PRESETS, ICON_SETS, OPS, PERIODS, SCALES, areasOf, cfCss, cfDesc, cfIconSvg, defaultVo, fmtOfRule, iconCount, lighten, mixColor, parseSqref, presetOf, ruleTouches, sqrefText, withAreas } from './cf';
import { addr } from '../formula';

/* ---------- hình xem trước ---------- */
export function BarPreview(p: { color: string; solid: boolean; big?: boolean }) {
  const bg = p.solid ? p.color : `linear-gradient(90deg, ${p.color}, ${lighten(p.color, 0.85)})`;
  return (
    <span className={'cfp-box' + (p.big ? ' big' : '')} aria-hidden>
      {[45, 85, 62, 28].map((w, i) => <span key={i} className="cfp-bar" style={{ width: `${w}%`, background: bg, borderColor: p.solid ? p.color : lighten(p.color, 0.3) }} />)}
    </span>
  );
}
export function ScalePreview(p: { colors: string[] }) {
  // hàng trên = giá trị lớn nhất (như hình mẫu của Excel)
  const col = (t: number) => (p.colors.length === 2 ? mixColor(p.colors[0], p.colors[1], t) : t <= 0.5 ? mixColor(p.colors[0], p.colors[1], t * 2) : mixColor(p.colors[1], p.colors[2], (t - 0.5) * 2));
  return (
    <span className="cfp-box cfp-scale" aria-hidden>
      {[1, 0.67, 0.33, 0].map((t) => <span key={t} className="cfp-row">{[0, 1, 2].map((k) => <span key={k} style={{ background: col(t) }} />)}</span>)}
    </span>
  );
}
export function IconsPreview(p: { set: string; reverse?: boolean }) {
  const n = iconCount(p.set);
  const idx = Array.from({ length: n }, (_, k) => (p.reverse ? k : n - 1 - k));
  return <span className="cfp-icons" aria-hidden>{idx.map((k) => <span key={k} dangerouslySetInnerHTML={{ __html: cfIconSvg(p.set, k) }} />)}</span>;
}
/** ô "AaBbCcYyZz" với định dạng của quy tắc */
export function FmtPreview(p: { fmt?: CfFmt; small?: boolean }) {
  const has = !!p.fmt && Object.keys(p.fmt).length > 0;
  return <span className={'cf-fmtprev' + (p.small ? ' small' : '')} style={has ? cfCss(p.fmt!) : undefined}>{has ? 'AaBbCcYyZz' : 'Chưa đặt định dạng'}</span>;
}
/** hình mẫu của một quy tắc (Quản lý quy tắc) */
export function RulePreview(p: { x: CF }) {
  const x = p.x;
  if (x.type === 'bar') return <span className="cf-rp"><BarPreview color={x.barColor ?? BAR_COLORS[0][0]} solid={!!x.barSolid} /></span>;
  if (x.type === 'scale') { const c = x.colors?.length ? x.colors : SCALES[0].colors; return <span className="cf-rp cf-rp-scale" style={{ background: `linear-gradient(90deg, ${c.join(', ')})` }} />; }
  if (x.type === 'icons') return <span className="cf-rp"><IconsPreview set={x.iconSet ?? '3Arrows'} reverse={x.reverse} /></span>;
  return <FmtPreview fmt={fmtOfRule(x)} small />;
}

/* ---------- nút chọn màu ---------- */
function ColorBtn(p: { value?: string; onChange: (c: string | undefined) => void; label: string; none?: string }) {
  const m = useMenu();
  return (
    <>
      <button type="button" className="cf-colbtn" aria-label={p.label} title={p.label}
        onClick={(e) => m.openBelow(e.currentTarget, colorItems((c) => p.onChange(c || undefined), { none: p.none, current: p.value }), 10)}>
        <span className="cf-colsw" style={{ background: p.value ?? 'transparent' }} />
        {!p.value && p.none && <span className="muted">{p.none}</span>}
        <ChevronDown size={12} />
      </button>
      {m.node}
    </>
  );
}
/** bảng màu đặt thẳng trong hộp thoại (thẻ Tô màu) */
function Palette(p: { value?: string; onChange: (c: string | undefined) => void }) {
  const items: MenuItem[] = colorItems((c) => p.onChange(c || undefined), { current: p.value });
  return (
    <div className="cf-palette">
      {items.map((it, i) => it.header ? <div key={i} className="cf-pal-head">{it.label}</div>
        : it.swatch ? <button key={i} type="button" className={'pm-sw' + (it.checked ? ' on' : '')} title={it.label} aria-label={it.label} style={{ background: it.swatch }} onClick={it.onClick} />
          : it.sep ? null : <button key={i} type="button" className="btn cf-pal-more" onClick={it.onClick}>{it.label}</button>)}
    </div>
  );
}

/* ---------- ô nhập tham chiếu có nút chọn trên trang tính ---------- */
export type Pick = { field: string; start: string } | null;
export const refFromSel = (sel: string) => { const [r0, c0, r1, c1] = sel.split(',').map(Number); const one = (r: number, c: number) => '$' + addr(r, c).replace(/(\d+)$/, '$$$1'); return '=' + (r0 === r1 && c0 === c1 ? one(r0, c0) : `${one(r0, c0)}:${one(r1, c1)}`); };
export function RefInput(p: { value: string; onChange: (v: string) => void; label: string; onPick?: () => void; width?: number; autoFocus?: boolean }) {
  return (
    <span className="ref-in cf-ref">
      <input value={p.value} aria-label={p.label} autoFocus={p.autoFocus} style={{ width: p.width }} onChange={(e) => p.onChange(e.target.value)} onFocus={(e) => e.currentTarget.select()} />
      {p.onPick && <button type="button" className="icon-btn" title="Chọn ô trên trang tính (hộp thoại thu nhỏ; bấm Xong để quay về)" aria-label={`Chọn ô cho ${p.label}`} onClick={p.onPick}><SquareDashedMousePointer size={15} strokeWidth={1.4} /></button>}
    </span>
  );
}
export function PickBar(p: { label: string; value: string; onChange: (v: string) => void; onDone: () => void }) {
  return (
    <div className="pick-bar" role="dialog" aria-label={p.label}>
      <SquareDashedMousePointer size={16} strokeWidth={1.4} />
      <b>{p.label}</b>
      <input value={p.value} onChange={(e) => p.onChange(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && p.onDone()} />
      <span className="muted">Chọn ô hoặc vùng trên trang tính</span>
      <button className="btn primary" onClick={p.onDone}><Check size={14} /> Xong</button>
    </div>
  );
}

/* ---------- Định dạng ô của quy tắc ---------- */
export function CfFormatDialog(p: { value?: CfFmt; onClose: () => void; onApply: (f: CfFmt) => void }) {
  const [f, setF] = useState<CfFmt>(p.value ?? {});
  const [tab, setTab] = useState<'font' | 'border' | 'fill'>('font');
  const up = (o: Partial<CfFmt>) => setF((x) => { const y: CfFmt = { ...x, ...o }; (Object.keys(y) as (keyof CfFmt)[]).forEach((k) => (y[k] === undefined || y[k] === false) && delete y[k]); return y; });
  const style = f.b && f.i ? 'bi' : f.b ? 'b' : f.i ? 'i' : 'n';
  const clear = () => (tab === 'font' ? up({ b: undefined, i: undefined, u: undefined, s: undefined, color: undefined }) : tab === 'border' ? up({ border: undefined }) : up({ fill: undefined }));
  return (
    <Dialog title="Định dạng ô" width={520} onClose={p.onClose} footer={<><button className="btn primary" onClick={() => p.onApply(f)}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="seg" role="tablist">
        {([['font', 'Phông chữ'], ['border', 'Viền'], ['fill', 'Tô màu']] as const).map(([k, l]) => <button key={k} role="tab" aria-selected={tab === k} className={tab === k ? 'on' : ''} onClick={() => setTab(k)}>{l}</button>)}
      </div>
      {tab === 'font' && (
        <div className="cf-fgrid">
          <label className="field">Kiểu phông
            <select size={4} aria-label="Kiểu phông" value={style} onChange={(e) => { const v = e.target.value; up({ b: v === 'b' || v === 'bi' || undefined, i: v === 'i' || v === 'bi' || undefined }); }}>
              <option value="n">Thường</option><option value="i">Nghiêng</option><option value="b">Đậm</option><option value="bi">Đậm nghiêng</option>
            </select>
          </label>
          <div className="cf-fcol">
            <label className="field">Gạch chân
              <select aria-label="Gạch chân" value={f.u ? '1' : ''} onChange={(e) => up({ u: e.target.value === '1' || undefined })}><option value="">Không</option><option value="1">Đơn</option></select>
            </label>
            <label className="field">Màu<ColorBtn label="Màu chữ" value={f.color} none="Tự động" onChange={(c) => up({ color: c })} /></label>
            <fieldset className="ps-sec"><legend>Hiệu ứng</legend>
              <label className="field inline"><input type="checkbox" checked={!!f.s} onChange={(e) => up({ s: e.target.checked || undefined })} /> Gạch ngang</label>
            </fieldset>
          </div>
          <p className="muted cf-note">Như Excel, định dạng có điều kiện chỉ đổi kiểu, gạch chân, màu và gạch ngang của chữ; phông và cỡ chữ giữ theo ô.</p>
        </div>
      )}
      {tab === 'border' && (
        <div className="cf-border">
          <div className="field">Kẻ sẵn
            <div className="cf-bpre">
              <button type="button" className={'btn' + (!f.border ? ' on' : '')} onClick={() => up({ border: undefined })}>Không viền</button>
              <button type="button" className={'btn' + (f.border ? ' on' : '')} onClick={() => up({ border: f.border ?? '#000000' })}>Viền ngoài</button>
            </div>
          </div>
          <label className="field">Màu đường viền<ColorBtn label="Màu đường viền" value={f.border} onChange={(c) => up({ border: c ?? '#000000' })} /></label>
        </div>
      )}
      {tab === 'fill' && (
        <div className="cf-fill">
          <div className="field">Màu nền
            <button type="button" className={'btn cf-nofill' + (!f.fill ? ' on' : '')} onClick={() => up({ fill: undefined })}>Không màu</button>
            <Palette value={f.fill} onChange={(c) => up({ fill: c })} />
          </div>
        </div>
      )}
      <div className="cf-prevrow">
        <span className="muted">Xem trước</span>
        <FmtPreview fmt={f} />
        <button type="button" className="btn" onClick={clear}>Xóa</button>
      </div>
    </Dialog>
  );
}

/* ---------- chọn định dạng mẫu (danh sách "với" của hộp thoại nhanh) ---------- */
function PresetSelect(p: { fmt?: CfFmt; onChange: (f: CfFmt) => void }) {
  const [custom, setCustom] = useState(false);
  const cur = presetOf(p.fmt);
  return (
    <>
      <select aria-label="Định dạng" value={cur} onChange={(e) => { const v = e.target.value; if (v === 'custom') setCustom(true); else p.onChange({ ...CF_PRESETS.find((x) => x.id === v)!.fmt }); }}>
        {CF_PRESETS.map((x) => <option key={x.id} value={x.id}>{x.label}</option>)}
        <option value="custom">Định dạng tùy chỉnh…</option>
      </select>
      {/* như Excel: Định dạng tùy chỉnh… bắt đầu từ định dạng trống (trừ khi đã tùy chỉnh trước đó) */}
      {custom && <CfFormatDialog value={cur === 'custom' ? p.fmt : {}} onClose={() => setCustom(false)} onApply={(f) => { p.onChange(f); setCustom(false); }} />}
    </>
  );
}

/* ---------- hộp thoại nhanh ---------- */
export type QuickKind = 'gt' | 'lt' | 'between' | 'eq' | 'text' | 'date' | 'dup' | 'top' | 'topPct' | 'bottom' | 'bottomPct' | 'above' | 'below';
const QUICK: Record<QuickKind, [string, string]> = {
  gt: ['Lớn hơn', 'Định dạng các ô LỚN HƠN:'], lt: ['Nhỏ hơn', 'Định dạng các ô NHỎ HƠN:'], between: ['Nằm giữa', 'Định dạng các ô NẰM GIỮA:'], eq: ['Bằng', 'Định dạng các ô BẰNG:'],
  text: ['Văn bản có chứa', 'Định dạng các ô CÓ CHỨA VĂN BẢN:'], date: ['Ngày xảy ra', 'Định dạng các ô chứa ngày XẢY RA:'], dup: ['Giá trị trùng lặp', 'Định dạng các ô chứa:'],
  top: ['10 mục đầu', 'Định dạng các ô XẾP HẠNG ĐẦU:'], topPct: ['10% đầu', 'Định dạng các ô XẾP HẠNG ĐẦU:'], bottom: ['10 mục cuối', 'Định dạng các ô XẾP HẠNG CUỐI:'], bottomPct: ['10% cuối', 'Định dạng các ô XẾP HẠNG CUỐI:'],
  above: ['Trên trung bình', 'Định dạng các ô TRÊN TRUNG BÌNH:'], below: ['Dưới trung bình', 'Định dạng các ô DƯỚI TRUNG BÌNH:'],
};
export function CfQuickDialog(p: { kind: QuickKind; area: Rect; init: { a?: string; b?: string; text?: string }; sel: string; onPreview: (x: CF | null) => void; onApply: (x: CF) => void; onClose: () => void }) {
  const k = p.kind;
  const [a, setA] = useState(p.init.a ?? '');
  const [b, setB] = useState(p.init.b ?? '');
  const [text, setText] = useState(p.init.text ?? '');
  const [period, setPeriod] = useState<NonNullable<CF['period']>>('yesterday');
  const [dupMode, setDupMode] = useState<'dup' | 'uniq'>('dup');
  const [rank, setRank] = useState(10);
  const [fmt, setFmt] = useState<CfFmt>({ ...CF_PRESETS[0].fmt });
  const [pick, setPick] = useState<Pick>(null);
  const build = (): CF | null => {
    const base = { ...p.area, fmt };
    switch (k) {
      case 'gt': case 'lt': case 'eq': return a.trim() ? { ...base, type: k, a: a.trim() } : null;
      case 'between': return a.trim() && b.trim() ? { ...base, type: 'between', a: a.trim(), b: b.trim() } : null;
      case 'text': return { ...base, type: 'text', text, textOp: 'contains' };
      case 'date': return { ...base, type: 'date', period };
      case 'dup': return { ...base, type: dupMode };
      case 'top': case 'topPct': case 'bottom': case 'bottomPct': return { ...base, type: k.startsWith('top') ? 'top' : 'bottom', rank: Math.max(1, Math.min(k.endsWith('Pct') ? 100 : 1000, rank || 1)), ...(k.endsWith('Pct') ? { pct: true } : {}) };
      case 'above': case 'below': return { ...base, type: k };
    }
  };
  const rule = build();
  const key = JSON.stringify(rule);
  const prev = useRef(p.onPreview); prev.current = p.onPreview;
  useEffect(() => { prev.current(rule); }, [key]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => () => prev.current(null), []);
  // chế độ chọn ô: vùng chọn đổi → điền tham chiếu tuyệt đối như Excel ($A$1)
  useEffect(() => { if (pick && p.sel !== pick.start) (pick.field === 'a' ? setA : setB)(refFromSel(p.sel)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  const [title, label] = QUICK[k];
  if (pick) return <PickBar label={title} value={pick.field === 'a' ? a : b} onChange={pick.field === 'a' ? setA : setB} onDone={() => setPick(null)} />;
  const ok = () => { if (rule) p.onApply(rule); };
  return (
    <Dialog title={title} clear width={k === 'between' ? 560 : 470} onClose={p.onClose}
      footer={<><button className="btn primary" disabled={!rule} onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="cf-quick" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        <div className="cf-q-label">{label}</div>
        <div className="cf-q-row">
          {(k === 'gt' || k === 'lt' || k === 'eq' || k === 'between') && <RefInput label={k === 'between' ? 'Giá trị đầu' : 'Giá trị'} value={a} onChange={setA} autoFocus onPick={() => setPick({ field: 'a', start: p.sel })} />}
          {k === 'between' && <><span>và</span><RefInput label="Giá trị cuối" value={b} onChange={setB} onPick={() => setPick({ field: 'b', start: p.sel })} /></>}
          {k === 'text' && <input aria-label="Văn bản" autoFocus value={text} onChange={(e) => setText(e.target.value)} />}
          {k === 'date' && <select aria-label="Khoảng thời gian" value={period} onChange={(e) => setPeriod(e.target.value as typeof period)}>{PERIODS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select>}
          {k === 'dup' && <select aria-label="Loại giá trị" value={dupMode} onChange={(e) => setDupMode(e.target.value as 'dup' | 'uniq')}><option value="dup">Trùng lặp</option><option value="uniq">Duy nhất</option></select>}
          {(k === 'top' || k === 'topPct' || k === 'bottom' || k === 'bottomPct') && <><input type="number" aria-label="Số mục" min={1} max={k.endsWith('Pct') ? 100 : 1000} style={{ width: 70 }} value={rank} onChange={(e) => setRank(+e.target.value)} autoFocus />{k.endsWith('Pct') && <span>%</span>}</>}
          {(k === 'above' || k === 'below') && <span className="muted">cho vùng đã chọn</span>}
          <span>{k === 'dup' ? 'giá trị với' : 'với'}</span>
          <PresetSelect fmt={fmt} onChange={setFmt} />
        </div>
      </div>
    </Dialog>
  );
}

/* ---------- Quy tắc định dạng mới / Sửa quy tắc ---------- */
type RT = 'value' | 'contains' | 'rank' | 'avg' | 'uniq' | 'expr';
const RTS: [RT, string][] = [
  ['value', 'Định dạng mọi ô dựa trên giá trị của chúng'], ['contains', 'Chỉ định dạng ô có chứa'], ['rank', 'Chỉ định dạng giá trị xếp đầu hoặc cuối'],
  ['avg', 'Chỉ định dạng giá trị trên hoặc dưới trung bình'], ['uniq', 'Chỉ định dạng giá trị duy nhất hoặc trùng lặp'], ['expr', 'Dùng công thức để xác định ô cần định dạng'],
];
const rtOf = (t: CF['type']): RT => (t === 'bar' || t === 'scale' || t === 'icons' ? 'value' : t === 'top' || t === 'bottom' ? 'rank' : t === 'above' || t === 'below' ? 'avg' : t === 'dup' || t === 'uniq' ? 'uniq' : t === 'expr' ? 'expr' : 'contains');
const VALUE_OPS: CF['type'][] = ['between', 'notBetween', 'eq', 'ne', 'gt', 'lt', 'ge', 'le'];
const VO_TYPES: [CfVo['t'], string][] = [['num', 'Số'], ['percent', 'Phần trăm'], ['formula', 'Công thức'], ['percentile', 'Phân vị']];
const voDefault = (t: CfVo['t'], pos: 'min' | 'mid' | 'max'): CfVo => (t === 'min' || t === 'max' ? { t } : { t, v: t === 'formula' ? '' : pos === 'min' ? '0' : pos === 'max' ? (t === 'num' ? '0' : '100') : '50' });
/** mốc thật sự khác mặc định thì mới lưu vo (để tệp ghi ra gọn như Excel) */
function normVo(x: CF): CF {
  const y = { ...x };
  if (!y.vo) return y;
  if (y.type === 'icons' && y.vo.every((v, k) => v.t === 'percent' && !v.gt && (k === 0 || !isNaN(+(v.v ?? ''))))) { y.thresholds = y.vo.map((v) => +(v.v ?? 0) || 0); delete y.vo; return y; }
  if (JSON.stringify(y.vo) === JSON.stringify(defaultVo({ ...y, vo: undefined }))) delete y.vo;
  return y;
}
function newOf(rt: RT, keep: CF): CF {
  const base: CF = { r0: keep.r0, c0: keep.c0, r1: keep.r1, c1: keep.c1, ...(keep.more ? { more: keep.more } : {}), type: 'gt' };
  const fmt = keep.fmt ?? undefined;
  switch (rt) {
    case 'value': return { ...base, type: 'scale', colors: [SCALES[0].colors[0], SCALES[0].colors[2]] };
    case 'contains': return { ...base, type: 'between', a: '', b: '', fmt };
    case 'rank': return { ...base, type: 'top', rank: 10, fmt };
    case 'avg': return { ...base, type: 'above', fmt };
    case 'uniq': return { ...base, type: 'dup', fmt };
    case 'expr': return { ...base, type: 'expr', formula: '', fmt };
  }
}

export function CfRuleDialog(p: { rule?: CF; area: Rect; sel?: string; onClose: () => void; onApply: (x: CF) => void }) {
  const [x, setX] = useState<CF>(() => p.rule ? { ...p.rule } : newOf('value', { ...p.area, type: 'gt' }));
  const [fmtDlg, setFmtDlg] = useState(false);
  const [err, setErr] = useState('');
  const [pick, setPick] = useState<Pick>(null);
  const rt = rtOf(x.type);
  const up = (o: Partial<CF>) => { setErr(''); setX((y) => ({ ...y, ...o })); };
  useEffect(() => { if (pick && p.sel && p.sel !== pick.start) up({ [pick.field]: refFromSel(p.sel) }); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  if (pick) return <PickBar label={p.rule ? 'Sửa quy tắc định dạng' : 'Quy tắc định dạng mới'} value={String((x as Record<string, unknown>)[pick.field] ?? '')} onChange={(v) => up({ [pick.field]: v })} onDone={() => setPick(null)} />;
  const pickFor = p.sel ? (field: string) => () => setPick({ field, start: p.sel! }) : () => undefined;
  const canPick = !!p.sel;

  const ok = () => {
    const y = normVo(x);
    if (['gt', 'lt', 'ge', 'le', 'eq', 'ne', 'between', 'notBetween'].includes(y.type)) {
      if (!(y.a ?? '').trim()) return setErr('Hãy nhập giá trị để so sánh.');
      if ((y.type === 'between' || y.type === 'notBetween') && !(y.b ?? '').trim()) return setErr('Hãy nhập cả hai giá trị.');
      y.a = y.a!.trim(); if (y.b !== undefined) y.b = y.b.trim();
      delete y.v;
    }
    if (y.type === 'expr' && !(y.formula ?? '').replace(/^=/, '').trim()) return setErr('Hãy nhập công thức.');
    if (y.type === 'expr') y.formula = y.formula!.replace(/^=/, '');
    if ((y.type === 'scale' || y.type === 'bar' || y.type === 'icons') && y.vo?.some((v) => v.t !== 'min' && v.t !== 'max' && !(v.v ?? '').trim())) return setErr('Hãy nhập giá trị cho từng mốc.');
    if (y.type === 'bar' || y.type === 'scale' || y.type === 'icons') { delete y.fmt; delete y.stop; }
    p.onApply(y);
  };

  /* --- mô tả quy tắc theo kiểu --- */
  let desc: ReactNode = null;
  if (rt === 'value') {
    const style = x.type === 'scale' ? (x.colors?.length === 2 ? 's2' : 's3') : x.type === 'bar' ? 'bar' : 'icons';
    const setStyle = (v: string) => {
      const keep = { r0: x.r0, c0: x.c0, r1: x.r1, c1: x.c1, ...(x.more ? { more: x.more } : {}) };
      if (v === 's2') setX({ ...keep, type: 'scale', colors: [SCALES[0].colors[0], SCALES[0].colors[2]] });
      else if (v === 's3') setX({ ...keep, type: 'scale', colors: [...SCALES[0].colors] });
      else if (v === 'bar') setX({ ...keep, type: 'bar', barColor: BAR_COLORS[0][0] });
      else setX({ ...keep, type: 'icons', iconSet: '3TrafficLights1' });
    };
    const vo = x.vo?.length ? x.vo : defaultVo(x);
    const setVo = (i: number, v: CfVo) => up({ vo: vo.map((o, j) => (j === i ? v : o)) });
    const voCell = (i: number, pos: 'min' | 'mid' | 'max') => {
      const types: [CfVo['t'], string][] = pos === 'min' ? [['min', 'Giá trị thấp nhất'], ...VO_TYPES] : pos === 'max' ? [['max', 'Giá trị cao nhất'], ...VO_TYPES] : VO_TYPES;
      const o = vo[i];
      return {
        type: <select aria-label={`Loại mốc ${pos === 'min' ? 'thấp nhất' : pos === 'max' ? 'cao nhất' : 'điểm giữa'}`} value={o.t} onChange={(e) => setVo(i, voDefault(e.target.value as CfVo['t'], pos))}>{types.map(([t, l]) => <option key={t} value={t}>{l}</option>)}</select>,
        val: <input aria-label={`Giá trị mốc ${pos === 'min' ? 'thấp nhất' : pos === 'max' ? 'cao nhất' : 'điểm giữa'}`} disabled={o.t === 'min' || o.t === 'max'} value={o.t === 'min' ? '(Giá trị thấp nhất)' : o.t === 'max' ? '(Giá trị cao nhất)' : o.v ?? ''} onChange={(e) => setVo(i, { ...o, v: e.target.value })} />,
      };
    };
    let body: ReactNode = null;
    if (x.type === 'scale') {
      const cols = x.colors?.length ? x.colors : SCALES[0].colors;
      const pos: ('min' | 'mid' | 'max')[] = cols.length === 2 ? ['min', 'max'] : ['min', 'mid', 'max'];
      const cells = pos.map((q, i) => voCell(i, q));
      body = (
        <>
          <table className="cf-vtab"><thead><tr><th />{pos.map((q) => <th key={q}>{q === 'min' ? 'Thấp nhất' : q === 'max' ? 'Cao nhất' : 'Điểm giữa'}</th>)}</tr></thead>
            <tbody>
              <tr><td>Loại:</td>{cells.map((c, i) => <td key={i}>{c.type}</td>)}</tr>
              <tr><td>Giá trị:</td>{cells.map((c, i) => <td key={i}>{c.val}</td>)}</tr>
              <tr><td>Màu:</td>{cols.map((c, i) => <td key={i}><ColorBtn label={`Màu ${pos[i] === 'min' ? 'thấp nhất' : pos[i] === 'max' ? 'cao nhất' : 'điểm giữa'}`} value={c} onChange={(v) => v && up({ colors: cols.map((o, j) => (j === i ? v : o)) })} /></td>)}</tr>
            </tbody>
          </table>
          <div className="cf-prevrow"><span className="muted">Xem trước:</span><span className="cf-scaleprev" style={{ background: `linear-gradient(90deg, ${cols.join(', ')})` }} /></div>
        </>
      );
    } else if (x.type === 'bar') {
      const cells = [voCell(0, 'min'), voCell(1, 'max')];
      const col = x.barColor ?? BAR_COLORS[0][0];
      body = (
        <>
          <label className="field inline"><input type="checkbox" checked={x.showValue === false} onChange={(e) => up({ showValue: e.target.checked ? false : undefined })} /> Chỉ hiện thanh</label>
          <table className="cf-vtab"><thead><tr><th /><th>Thấp nhất</th><th>Cao nhất</th></tr></thead>
            <tbody><tr><td>Loại:</td>{cells.map((c, i) => <td key={i}>{c.type}</td>)}</tr><tr><td>Giá trị:</td>{cells.map((c, i) => <td key={i}>{c.val}</td>)}</tr></tbody>
          </table>
          <fieldset className="ps-sec"><legend>Hình thức thanh</legend>
            <div className="cf-q-row">
              <label className="field">Tô<select aria-label="Kiểu tô thanh" value={x.barSolid ? 'solid' : 'grad'} onChange={(e) => up({ barSolid: e.target.value === 'solid' || undefined })}><option value="solid">Tô đặc</option><option value="grad">Tô chuyển sắc</option></select></label>
              <label className="field">Màu<ColorBtn label="Màu thanh" value={col} onChange={(v) => v && up({ barColor: v })} /></label>
              <span className="muted">Xem trước</span><BarPreview color={col} solid={!!x.barSolid} big />
            </div>
          </fieldset>
        </>
      );
    } else {
      const set = x.iconSet ?? '3TrafficLights1', n = iconCount(set);
      const vos = x.vo?.length === n ? x.vo : defaultVo(x);
      const setV = (i: number, v: CfVo) => up({ vo: vos.map((o, j) => (j === i ? v : o)), thresholds: undefined });
      body = (
        <>
          <div className="cf-q-row">
            <label className="field">Kiểu biểu tượng
              <select aria-label="Kiểu biểu tượng" value={set} onChange={(e) => up({ iconSet: e.target.value, vo: undefined, thresholds: undefined })}>
                {ICON_SETS.map((g) => <optgroup key={g.group} label={g.group}>{g.sets.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}</optgroup>)}
              </select>
            </label>
            <IconsPreview set={set} reverse={x.reverse} />
            <button type="button" className="btn" onClick={() => up({ reverse: !x.reverse || undefined })}>Đảo thứ tự biểu tượng</button>
            <label className="field inline"><input type="checkbox" checked={x.showValue === false} onChange={(e) => up({ showValue: e.target.checked ? false : undefined })} /> Chỉ hiện biểu tượng</label>
          </div>
          <div className="cf-icrows" role="table" aria-label="Mốc biểu tượng">
            <div className="cf-icrow head" role="row"><span>Biểu tượng</span><span /><span>Giá trị</span><span>Loại</span></div>
            {Array.from({ length: n }, (_, j) => n - 1 - j).map((k) => {
              const o = vos[k];
              const icon = <span dangerouslySetInnerHTML={{ __html: cfIconSvg(set, x.reverse ? n - 1 - k : k) }} />;
              const unit = (o2?: CfVo) => (o2?.t === 'percent' ? ' %' : o2?.t === 'percentile' ? ' (phân vị)' : '');
              if (k === 0) return <div key={k} className="cf-icrow" role="row">{icon}<span className="muted">khi {vos[1]?.gt ? '<=' : '<'} {vos[1]?.v ?? ''}{unit(vos[1])}</span><span /><span /></div>;
              return (
                <div key={k} className="cf-icrow" role="row">{icon}
                  <span className="cf-q-row" title={k < n - 1 ? `và ${vos[k + 1]?.gt ? '<=' : '<'} ${vos[k + 1]?.v ?? ''}${unit(vos[k + 1])}` : undefined}>khi giá trị <select aria-label={`So sánh mốc ${k}`} value={o.gt ? '>' : '>='} onChange={(e) => setV(k, { ...o, gt: e.target.value === '>' || undefined })}><option value=">=">&gt;=</option><option value=">">&gt;</option></select></span>
                  <input aria-label={`Giá trị mốc ${k}`} value={o.v ?? ''} onChange={(e) => setV(k, { ...o, v: e.target.value })} />
                  <select aria-label={`Loại mốc ${k}`} value={o.t} onChange={(e) => setV(k, { ...voDefault(e.target.value as CfVo['t'], 'mid'), ...(o.gt ? { gt: true } : {}) })}>{VO_TYPES.map(([t, l]) => <option key={t} value={t}>{l}</option>)}</select>
                </div>
              );
            })}
          </div>
        </>
      );
    }
    desc = (
      <>
        <div className="cf-sub">Định dạng mọi ô dựa trên giá trị của chúng:</div>
        <label className="field inline">Kiểu định dạng:
          <select aria-label="Kiểu định dạng" value={style} onChange={(e) => setStyle(e.target.value)}>
            <option value="s2">Thang 2 màu</option><option value="s3">Thang 3 màu</option><option value="bar">Thanh dữ liệu</option><option value="icons">Bộ biểu tượng</option>
          </select>
        </label>
        {body}
      </>
    );
  } else {
    let head: ReactNode = null;
    if (rt === 'contains') {
      const what = VALUE_OPS.includes(x.type) ? 'value' : x.type;
      const setWhat = (w: string) => {
        const keep = { ...x }; ['a', 'b', 'v', 'text', 'textOp', 'period'].forEach((k) => delete (keep as Record<string, unknown>)[k]);
        if (w === 'value') setX({ ...keep, type: 'between', a: '', b: '' });
        else if (w === 'text') setX({ ...keep, type: 'text', text: '', textOp: 'contains' });
        else if (w === 'date') setX({ ...keep, type: 'date', period: 'yesterday' });
        else setX({ ...keep, type: w as CF['type'] });
      };
      const a = x.a ?? (x.v !== undefined ? String(x.v) : '');
      head = (
        <>
          <div className="cf-sub">Chỉ định dạng ô có:</div>
          <div className="cf-q-row">
            <select aria-label="Loại điều kiện" value={what} onChange={(e) => setWhat(e.target.value)}>
              <option value="value">Giá trị ô</option><option value="text">Văn bản cụ thể</option><option value="date">Ngày xảy ra</option>
              <option value="blank">Ô trống</option><option value="noBlank">Ô không trống</option><option value="err">Lỗi</option><option value="noErr">Không có lỗi</option>
            </select>
            {what === 'value' && <>
              <select aria-label="Phép so sánh" value={x.type} onChange={(e) => up({ type: e.target.value as CF['type'] })}>{OPS.map(([t, , l]) => <option key={t} value={t}>{l.toLowerCase()}</option>)}</select>
              <RefInput label="Giá trị" value={a} onChange={(v) => up({ a: v, v: undefined })} onPick={canPick ? pickFor('a') : undefined} width={110} />
              {(x.type === 'between' || x.type === 'notBetween') && <><span>và</span><RefInput label="Giá trị cuối" value={x.b ?? ''} onChange={(v) => up({ b: v })} onPick={canPick ? pickFor('b') : undefined} width={110} /></>}
            </>}
            {what === 'text' && <>
              <select aria-label="Phép so sánh văn bản" value={x.textOp ?? 'contains'} onChange={(e) => up({ textOp: e.target.value as CF['textOp'] })}>
                <option value="contains">có chứa</option><option value="notContains">không chứa</option><option value="begins">bắt đầu bằng</option><option value="ends">kết thúc bằng</option>
              </select>
              <input aria-label="Văn bản" value={x.text ?? ''} onChange={(e) => up({ text: e.target.value })} />
            </>}
            {what === 'date' && <select aria-label="Khoảng thời gian" value={x.period ?? 'yesterday'} onChange={(e) => up({ period: e.target.value as CF['period'] })}>{PERIODS.map(([v, l]) => <option key={v} value={v}>{l}</option>)}</select>}
          </div>
        </>
      );
    } else if (rt === 'rank') {
      head = (
        <>
          <div className="cf-sub">Định dạng các giá trị xếp hạng:</div>
          <div className="cf-q-row">
            <select aria-label="Đầu hoặc cuối" value={x.type} onChange={(e) => up({ type: e.target.value as CF['type'] })}><option value="top">Đầu</option><option value="bottom">Cuối</option></select>
            <input type="number" aria-label="Số mục" min={1} max={x.pct ? 100 : 1000} style={{ width: 70 }} value={x.rank ?? 10} onChange={(e) => up({ rank: Math.max(1, +e.target.value || 1) })} />
            <label className="field inline"><input type="checkbox" checked={!!x.pct} onChange={(e) => up({ pct: e.target.checked || undefined })} /> % của vùng chọn</label>
          </div>
        </>
      );
    } else if (rt === 'avg') {
      const v = (x.type === 'above' ? 'a' : 'b') + (x.eqAvg ? 'e' : '');
      head = (
        <>
          <div className="cf-sub">Định dạng các giá trị:</div>
          <div className="cf-q-row">
            <select aria-label="Trên hoặc dưới trung bình" value={v} onChange={(e) => up({ type: e.target.value[0] === 'a' ? 'above' : 'below', eqAvg: e.target.value.endsWith('e') || undefined })}>
              <option value="a">trên</option><option value="b">dưới</option><option value="ae">bằng hoặc trên</option><option value="be">bằng hoặc dưới</option>
            </select>
            <span>trung bình của vùng chọn</span>
          </div>
        </>
      );
    } else if (rt === 'uniq') {
      head = (
        <>
          <div className="cf-sub">Định dạng tất cả:</div>
          <div className="cf-q-row">
            <select aria-label="Trùng lặp hoặc duy nhất" value={x.type} onChange={(e) => up({ type: e.target.value as CF['type'] })}><option value="dup">trùng lặp</option><option value="uniq">duy nhất</option></select>
            <span>giá trị trong vùng chọn</span>
          </div>
        </>
      );
    } else {
      head = (
        <>
          <div className="cf-sub">Định dạng các giá trị mà công thức này đúng:</div>
          <input aria-label="Công thức" className="cf-formula" placeholder="=$A1>100" value={x.formula ? '=' + x.formula.replace(/^=/, '') : ''} onChange={(e) => up({ formula: e.target.value.replace(/^=/, '') })} />
          <p className="muted cf-note">Công thức viết cho ô trên cùng bên trái của vùng áp dụng ({addr(x.r0, x.c0)}); tham chiếu không có dấu $ sẽ dời theo từng ô như Excel.</p>
        </>
      );
    }
    desc = (
      <>
        {head}
        <div className="cf-prevrow"><span className="muted">Xem trước:</span><FmtPreview fmt={x.fmt} /><button type="button" className="btn" onClick={() => setFmtDlg(true)}>Định dạng…</button></div>
      </>
    );
  }
  return (
    <Dialog title={p.rule ? 'Sửa quy tắc định dạng' : 'Quy tắc định dạng mới'} width={600} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="cf-sub">Chọn kiểu quy tắc:</div>
      <div className="cf-rtlist" role="listbox" aria-label="Kiểu quy tắc">
        {RTS.map(([k, l]) => <button key={k} type="button" role="option" aria-selected={rt === k} className={rt === k ? 'on' : ''} onClick={() => rt !== k && setX(newOf(k, x))}>▸ {l}</button>)}
      </div>
      <div className="cf-sub">Chỉnh sửa mô tả quy tắc:</div>
      <div className="cf-desc">{desc}</div>
      {err && <div className="cf-err" role="alert">{err}</div>}
      {fmtDlg && <CfFormatDialog value={x.fmt} onClose={() => setFmtDlg(false)} onApply={(f) => { up({ fmt: f }); setFmtDlg(false); }} />}
    </Dialog>
  );
}

/* ---------- Trình quản lý quy tắc ---------- */
type Row = { id: number; x: CF };
export function CfManageDialog(p: { rules: CF[]; sel: Rect; onClose: () => void; onApply: (rules: CF[]) => void }) {
  const nextId = useRef(0);
  const wrap = (x: CF): Row => ({ id: ++nextId.current, x });
  const [rows, setRows] = useState<Row[]>(() => p.rules.map(wrap));
  const [scope, setScope] = useState<'sel' | 'sheet'>(p.rules.some((x) => ruleTouches(x, p.sel)) ? 'sel' : 'sheet');
  const [cur, setCur] = useState<number | null>(null);
  const [edit, setEdit] = useState<null | { id?: number }>(null);
  const [refs, setRefs] = useState<Record<number, string>>({});
  const [dirty, setDirty] = useState(false);
  const shown = rows.filter((r) => scope === 'sheet' || ruleTouches(r.x, p.sel));
  const curRow = shown.find((r) => r.id === cur) ?? null;
  const change = (f: (rs: Row[]) => Row[]) => { setRows(f); setDirty(true); };
  const move = (d: -1 | 1) => {
    if (!curRow) return;
    const vi = shown.indexOf(curRow), other = shown[vi + d];
    if (!other) return;
    change((rs) => { const a = rs.indexOf(curRow), b = rs.indexOf(other); const out = [...rs]; [out[a], out[b]] = [out[b], out[a]]; return out; });
  };
  const badRef = Object.entries(refs).some(([, v]) => !parseSqref(v));
  const commit = () => {
    if (badRef) return false;
    p.onApply(rows.map((r) => (refs[r.id] !== undefined ? withAreas(r.x, parseSqref(refs[r.id])!) : r.x)));
    setDirty(false);
    return true;
  };
  return (
    <Dialog title="Trình quản lý quy tắc định dạng có điều kiện" width={760} onClose={p.onClose}
      footer={<><button className="btn primary" disabled={badRef} onClick={() => commit() && p.onClose()}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn" disabled={!dirty || badRef} onClick={commit}>Áp dụng</button></>}>
      <label className="field inline">Hiện quy tắc định dạng cho:
        <select aria-label="Hiện quy tắc cho" value={scope} onChange={(e) => setScope(e.target.value as 'sel' | 'sheet')}><option value="sel">Vùng chọn hiện tại</option><option value="sheet">Trang tính này</option></select>
      </label>
      <div className="cf-mtools">
        <button className="btn" onClick={() => setEdit({})}><FilePlus2 size={14} /> Quy tắc mới…</button>
        <button className="btn" disabled={!curRow} onClick={() => curRow && setEdit({ id: curRow.id })}><Pencil size={14} /> Sửa quy tắc…</button>
        <button className="btn" disabled={!curRow} onClick={() => { if (!curRow) return; change((rs) => rs.filter((r) => r !== curRow)); setCur(null); }}><Trash2 size={14} /> Xóa quy tắc</button>
        <button className="btn" disabled={!curRow} onClick={() => { if (!curRow) return; const dup = wrap({ ...curRow.x }); change((rs) => { const i = rs.indexOf(curRow); return [...rs.slice(0, i + 1), dup, ...rs.slice(i + 1)]; }); setCur(dup.id); }}><Copy size={14} /> Nhân đôi quy tắc</button>
        <button className="icon-btn" aria-label="Chuyển lên (ưu tiên cao hơn)" title="Chuyển lên (ưu tiên cao hơn)" disabled={!curRow || shown.indexOf(curRow) === 0} onClick={() => move(-1)}><ArrowUp size={15} /></button>
        <button className="icon-btn" aria-label="Chuyển xuống" title="Chuyển xuống" disabled={!curRow || shown.indexOf(curRow) === shown.length - 1} onClick={() => move(1)}><ArrowDown size={15} /></button>
      </div>
      <div className="cf-mtable" role="table" aria-label="Quy tắc định dạng có điều kiện">
        <div className="cf-mrow head" role="row"><span>Quy tắc (áp dụng theo thứ tự hiển thị)</span><span>Định dạng</span><span>Áp dụng cho</span><span>Dừng nếu đúng</span></div>
        {shown.length === 0 && <div className="cf-mempty muted">{scope === 'sel' ? 'Vùng chọn chưa có quy tắc nào. Chọn "Trang tính này" để xem mọi quy tắc.' : 'Trang tính chưa có quy tắc nào.'}</div>}
        {shown.map((r) => {
          const ref = refs[r.id] ?? sqrefText(r.x);
          const bad = refs[r.id] !== undefined && !parseSqref(refs[r.id]);
          const vis = r.x.type === 'bar' || r.x.type === 'scale' || r.x.type === 'icons';
          return (
            <div key={r.id} role="row" aria-selected={cur === r.id} className={'cf-mrow' + (cur === r.id ? ' on' : '')} onMouseDown={() => setCur(r.id)} onDoubleClick={() => setEdit({ id: r.id })}>
              <span className="cf-mdesc">{cfDesc(r.x)}</span>
              <span><RulePreview x={r.x} /></span>
              <span><input aria-label="Áp dụng cho" className={bad ? 'bad' : ''} value={ref} onChange={(e) => { setRefs((o) => ({ ...o, [r.id]: e.target.value })); setDirty(true); }} title={bad ? 'Tham chiếu không hợp lệ' : 'Vùng áp dụng, vd. =$A$1:$A$20,$C$1:$C$20'} /></span>
              <span><input type="checkbox" aria-label="Dừng nếu đúng" disabled={vis} title={vis ? 'Thanh dữ liệu, thang màu và bộ biểu tượng không dùng "Dừng nếu đúng" (như Excel)' : 'Ô thỏa quy tắc này thì không xét các quy tắc bên dưới'} checked={!!r.x.stop} onChange={(e) => change((rs) => rs.map((o) => (o === r ? { ...o, x: { ...o.x, stop: e.target.checked || undefined } } : o)))} /></span>
            </div>
          );
        })}
      </div>
      {edit && (() => {
        const row = edit.id !== undefined ? rows.find((r) => r.id === edit.id) : undefined;
        const base = row ? (refs[row.id] !== undefined && parseSqref(refs[row.id]) ? withAreas(row.x, parseSqref(refs[row.id])!) : row.x) : undefined;
        return (
          <CfRuleDialog rule={base} area={p.sel} onClose={() => setEdit(null)} onApply={(y) => {
            if (row) { change((rs) => rs.map((o) => (o === row ? { ...o, x: y } : o))); setRefs((o) => { const n = { ...o }; delete n[row.id]; return n; }); }
            else { const nr = wrap(y); change((rs) => [nr, ...rs]); setCur(nr.id); }
            setEdit(null);
          }} />
        );
      })()}
    </Dialog>
  );
}

/** chữ cho ô "Áp dụng cho" của một vùng chọn */
export const areaText = (x: Rect) => sqrefText({ ...x, type: 'gt' });
export { areasOf };
