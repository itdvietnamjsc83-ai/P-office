import { DEFAULT_LHF, lhCss, lhWord } from './lineh';
import { ColorField } from '../../shell/colors';
import { borderOut, setIndent } from './pborder';
import { useState, type CSSProperties } from 'react';
import { Dialog, VisualSelect, notify } from '../../shell/ui';
import { AlignCenter, AlignJustify, AlignLeft, AlignRight } from 'lucide-react';
import { leaderIcon, lsOptIcon, specialIcon, tabAlignIcon, ulIcon } from '../../shell/menu-icons';

/* ======== Hộp thoại Phông chữ (Ctrl+D): thẻ Phông + Nâng cao, Hiệu ứng văn bản, Đặt làm mặc định ======== */
export type FontSpec = {
  family: string; style: 'r' | 'i' | 'b' | 'bi'; size: number; color: string;
  ul: 'none' | 'single' | 'double' | 'dotted' | 'dashed' | 'wavy' | 'thick' | 'words'; ulColor: string;
  strike: boolean; dstrike: boolean; sup: boolean; sub: boolean; smallCaps: boolean; allCaps: boolean; hidden: boolean;
  scale: number; spacing: 'normal' | 'expanded' | 'condensed'; spacingBy: number; position: 'normal' | 'raised' | 'lowered'; positionBy: number;
  kern: boolean; kernFrom: number; liga: 'none' | 'standard' | 'contextual' | 'all'; numSpacing: 'default' | 'proportional' | 'tabular'; numForms: 'default' | 'lining' | 'oldstyle'; ss: number;
  fx: { shadow: boolean; outline: boolean; outlineColor: string; glow: boolean; glowColor: string; reflect: boolean };
};
export const defaultFontSpec = (family: string, size: number): FontSpec => ({
  family, style: 'r', size, color: '#000000', ul: 'none', ulColor: '#000000', strike: false, dstrike: false, sup: false, sub: false, smallCaps: false, allCaps: false, hidden: false,
  scale: 100, spacing: 'normal', spacingBy: 1, position: 'normal', positionBy: 3, kern: false, kernFrom: 12, liga: 'standard', numSpacing: 'default', numForms: 'default', ss: 0,
  fx: { shadow: false, outline: false, outlineColor: '#3C81B5', glow: false, glowColor: '#fde047', reflect: false },
});

/** Chuyển thông số phông thành CSS áp lên đoạn chữ đã chọn. */
export function fontCss(f: FontSpec): CSSProperties {
  const deco: string[] = [];
  if (f.ul !== 'none') deco.push('underline');
  if (f.strike || f.dstrike) deco.push('line-through');
  const shadows: string[] = [];
  if (f.fx.shadow) shadows.push('1.5px 1.5px 2px rgba(0,0,0,.35)');
  if (f.fx.glow) shadows.push(`0 0 6px ${f.fx.glowColor}`, `0 0 10px ${f.fx.glowColor}`);
  return {
    fontFamily: f.family,
    fontSize: f.size + 'pt',
    fontWeight: f.style === 'b' || f.style === 'bi' ? 700 : 400,
    fontStyle: f.style === 'i' || f.style === 'bi' ? 'italic' : 'normal',
    color: f.color,
    textDecorationLine: deco.join(' ') || 'none',
    textDecorationStyle: f.dstrike ? 'double' : f.ul === 'double' ? 'double' : f.ul === 'dotted' ? 'dotted' : f.ul === 'dashed' ? 'dashed' : f.ul === 'wavy' ? 'wavy' : 'solid',
    textDecorationColor: f.ul !== 'none' ? f.ulColor : undefined,
    textDecorationThickness: f.ul === 'thick' ? '2px' : undefined,
    textDecorationSkipInk: 'auto',
    verticalAlign: f.sup ? 'super' : f.sub ? 'sub' : f.position === 'raised' ? f.positionBy + 'pt' : f.position === 'lowered' ? -f.positionBy + 'pt' : 'baseline',
    fontVariantCaps: f.smallCaps ? 'small-caps' : 'normal',
    textTransform: f.allCaps ? 'uppercase' : 'none',
    letterSpacing: f.spacing === 'expanded' ? f.spacingBy + 'pt' : f.spacing === 'condensed' ? -f.spacingBy + 'pt' : 'normal',
    fontKerning: f.kern ? 'normal' : 'none',
    fontVariantLigatures: f.liga === 'none' ? 'none' : f.liga === 'standard' ? 'common-ligatures' : f.liga === 'contextual' ? 'common-ligatures contextual' : 'common-ligatures discretionary-ligatures contextual',
    fontVariantNumeric: [f.numSpacing === 'proportional' ? 'proportional-nums' : f.numSpacing === 'tabular' ? 'tabular-nums' : '', f.numForms === 'lining' ? 'lining-nums' : f.numForms === 'oldstyle' ? 'oldstyle-nums' : ''].filter(Boolean).join(' ') || 'normal',
    fontFeatureSettings: f.ss ? `"ss${String(f.ss).padStart(2, '0')}"` : 'normal',
    display: f.scale !== 100 ? 'inline-block' : undefined,
    transform: f.scale !== 100 ? `scaleX(${f.scale / 100})` : undefined,
    transformOrigin: f.scale !== 100 ? 'left' : undefined,
    textShadow: shadows.join(', ') || undefined,
    WebkitTextStroke: f.fx.outline ? `0.6px ${f.fx.outlineColor}` : undefined,
    WebkitBoxReflect: f.fx.reflect ? 'below 0 linear-gradient(transparent 55%, rgba(255,255,255,.35))' : undefined,
  } as CSSProperties;
}

const DECO = ['textDecorationLine', 'textDecorationStyle', 'textDecorationColor', 'textDecorationThickness', 'textDecorationSkipInk'], SCALE = ['display', 'transform', 'transformOrigin'];
const FONT_CSS: Record<keyof FontSpec, string[]> = {
  family: ['fontFamily'], style: ['fontWeight', 'fontStyle'], size: ['fontSize'], color: ['color'], ul: DECO, ulColor: DECO, strike: DECO, dstrike: DECO,
  sup: ['verticalAlign'], sub: ['verticalAlign'], position: ['verticalAlign'], positionBy: ['verticalAlign'], smallCaps: ['fontVariantCaps', 'textTransform'], allCaps: ['fontVariantCaps', 'textTransform'], hidden: [],
  scale: SCALE, spacing: ['letterSpacing'], spacingBy: ['letterSpacing'], kern: ['fontKerning'], kernFrom: ['fontKerning'], liga: ['fontVariantLigatures'],
  numSpacing: ['fontVariantNumeric'], numForms: ['fontVariantNumeric'], ss: ['fontFeatureSettings'], fx: ['textShadow', 'WebkitTextStroke', 'WebkitBoxReflect'],
};
/** chỉ phần CSS của những mục người dùng vừa đổi trong hộp Phông chữ: đổi cỡ thì màu, đậm nghiêng của từng chữ giữ nguyên */
export function fontCssOf(f: FontSpec, keys: Iterable<keyof FontSpec>): CSSProperties {
  const all = fontCss(f) as Record<string, unknown>, out: Record<string, unknown> = {};
  for (const k of keys) for (const c of FONT_CSS[k]) out[c] = all[c] ?? '';
  return out as CSSProperties;
}

/** đường gạch cần đặt khi người dùng đổi mục gạch chân, gạch ngang: null = bỏ, không có = giữ nguyên của từng chữ */
export type DecoSet = { ul?: Record<string, string> | null; ulWords?: boolean; strike?: Record<string, string> | null; hidden?: boolean };
export function decoOf(f: FontSpec, keys: Set<keyof FontSpec>): DecoSet {
  const o: DecoSet = {}, all = fontCss(f) as Record<string, string>;
  if (keys.has('ul') || keys.has('ulColor')) { o.ul = f.ul === 'none' ? null : { textDecorationStyle: all.textDecorationStyle === 'solid' ? '' : all.textDecorationStyle, textDecorationColor: f.ulColor === '#000000' ? '' : f.ulColor, textDecorationThickness: all.textDecorationThickness ?? '' }; o.ulWords = f.ul === 'words'; }
  if (keys.has('strike') || keys.has('dstrike')) o.strike = f.strike || f.dstrike ? { textDecorationStyle: f.dstrike ? 'double' : '' } : null;
  if (keys.has('hidden')) o.hidden = f.hidden;
  return o;
}
/** thông số đang có của chữ đầu vùng chọn, để hộp Phông chữ mở ra hiện đúng (màu, chữ hoa, giãn cách, nâng hạ, kiểu gạch…) */
export function readFontSpec(e: Element): Partial<FontSpec> {
  const cs = getComputedStyle(e), o: Partial<FontSpec> = {}, pt = (v: string) => Math.round(parseFloat(v) * 7.5) / 10, hex = (v: string) => { const m = v.match(/^rgba?\((\d+), (\d+), (\d+)/); return m ? '#' + m.slice(1, 4).map((x) => (+x).toString(16).padStart(2, '0')).join('') : '#000000'; };
  o.color = hex(cs.color); o.smallCaps = cs.fontVariantCaps === 'small-caps'; o.allCaps = cs.textTransform === 'uppercase'; o.hidden = !!e.closest('.hid');
  const ls = parseFloat(cs.letterSpacing); if (ls) { o.spacing = ls > 0 ? 'expanded' : 'condensed'; o.spacingBy = Math.abs(pt(cs.letterSpacing)); }
  for (let x: Element | null = e; x && !/^(P|H[1-6]|LI|TD|TH|DIV)$/.test(x.tagName); x = x.parentElement) {
    const sx = (x as HTMLElement).style.transform.match(/scaleX\(([\d.]+)\)/); if (sx && !o.scale) o.scale = Math.round(+sx[1] * 100);
    const s = getComputedStyle(x), va = parseFloat(s.verticalAlign), st = s.textDecorationStyle;
    if (va && !o.position) { o.position = va > 0 ? 'raised' : 'lowered'; o.positionBy = Math.abs(pt(s.verticalAlign)); }
    if (s.textDecorationLine.includes('underline') && !o.ul) { o.ul = x.classList.contains('ulw') ? 'words' : st !== 'solid' ? st as FontSpec['ul'] : parseFloat(s.textDecorationThickness) >= 2 ? 'thick' : 'single'; o.ulColor = hex(s.textDecorationColor); }
    if (s.textDecorationLine.includes('line-through') && st === 'double' && !s.textDecorationLine.includes('underline')) { o.dstrike = true; o.strike = false; }
  }
  return o;
}

const STYLES: [FontSpec['style'], string][] = [['r', 'Thường'], ['i', 'Nghiêng'], ['b', 'Đậm'], ['bi', 'Đậm nghiêng']];
const SIZES = [8, 9, 10, 10.5, 11, 12, 13, 13.5, 14, 16, 18, 20, 24, 28, 36, 48, 72];

export function FontDialog(p: { fonts: string[]; init: FontSpec; onClose: () => void; onApply: (f: FontSpec, css: CSSProperties, deco?: DecoSet) => void; /** vùng chọn có chỗ gạch ngang, có chỗ không */ mixStrike?: boolean; onDefault: (f: FontSpec, scope: 'doc' | 'all') => void }) {
  const [f, setF] = useState<FontSpec>(p.init);
  const [keys] = useState(() => new Set<keyof FontSpec>());
  const [tab, setTab] = useState<'f' | 'a'>('f');
  const [fx, setFx] = useState(false);
  const [def, setDef] = useState(false);
  const u = (patch: Partial<FontSpec>) => { (Object.keys(patch) as (keyof FontSpec)[]).forEach((k) => keys.add(k)); setF((o) => ({ ...o, ...patch })); };
  const ck = (k: keyof FontSpec, label: string, extra?: Partial<FontSpec>) => <label className="check"><input type="checkbox" ref={(e) => { if (e) e.indeterminate = k === 'strike' && !!p.mixStrike && !keys.has('strike') && !keys.has('dstrike'); }} checked={!!f[k]} onChange={(e) => u({ [k]: e.target.checked, ...(e.target.checked ? extra : {}) } as Partial<FontSpec>)} /> {label}</label>;
  return (
    <Dialog title="Phông chữ" onClose={p.onClose} width={600} footer={<>
      <button className="btn" onClick={() => setDef(true)}>Đặt làm mặc định</button>
      <button className="btn" onClick={() => setFx(true)}>Hiệu ứng văn bản…</button>
      <span style={{ flex: 1 }} />
      <button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(f, fontCssOf(f, keys), decoOf(f, keys))}>OK</button></>}>
      <div className="seg">
        <button className={tab === 'f' ? 'on' : ''} onClick={() => setTab('f')}>Phông</button>
        <button className={tab === 'a' ? 'on' : ''} onClick={() => setTab('a')}>Nâng cao</button>
      </div>
      {tab === 'f' ? (
        <>
          <div className="fd-top">
            <div className="fd-col"><label>Phông chữ</label><input value={f.family} onChange={(e) => u({ family: e.target.value })} /><div className="fd-list">{p.fonts.map((x) => <button key={x} className={x === f.family ? 'on' : ''} style={{ fontFamily: x }} onClick={() => u({ family: x })}>{x}</button>)}</div></div>
            <div className="fd-col"><label>Kiểu chữ</label><input readOnly value={STYLES.find((s) => s[0] === f.style)![1]} /><div className="fd-list">{STYLES.map(([k, l]) => <button key={k} className={k === f.style ? 'on' : ''} onClick={() => u({ style: k })}>{l}</button>)}</div></div>
            <div className="fd-col sm"><label>Cỡ (pt)</label><input type="number" step={0.5} min={1} max={1638} value={f.size} onChange={(e) => u({ size: +e.target.value || f.size })} /><div className="fd-list">{SIZES.map((x) => <button key={x} className={x === f.size ? 'on' : ''} onClick={() => u({ size: x })}>{String(x).replace('.', ',')}</button>)}</div></div>
          </div>
          <div className="form-grid three">
            <label className="field">Màu chữ<ColorField label="Màu chữ" value={f.color} onChange={(c) => u({ color: c })} /></label>
            <label className="field">Kiểu gạch chân<VisualSelect value={f.ul} onChange={(v) => u({ ul: v })} options={([['none', '(không)'], ['single', 'Gạch đơn'], ['words', 'Chỉ gạch dưới từ'], ['double', 'Gạch đôi'], ['thick', 'Gạch đậm'], ['dotted', 'Chấm'], ['dashed', 'Nét đứt'], ['wavy', 'Gợn sóng']] as [FontSpec['ul'], string][]).map(([v, l]) => ({ value: v, label: l, icon: ulIcon(v) }))} /></label>
            <label className="field">Màu gạch chân<ColorField label="Màu gạch chân" value={f.ulColor} disabled={f.ul === 'none'} onChange={(c) => u({ ulColor: c })} /></label>
          </div>
          <div className="bd-lab">Hiệu ứng</div>
          <div className="form-grid three">
            {ck('strike', 'Gạch ngang', { dstrike: false })}{ck('smallCaps', 'Chữ hoa nhỏ', { allCaps: false })}{ck('sup', 'Chỉ số trên', { sub: false })}
            {ck('dstrike', 'Gạch ngang đôi', { strike: false })}{ck('allCaps', 'Tất cả chữ hoa', { smallCaps: false })}{ck('sub', 'Chỉ số dưới', { sup: false })}
            {ck('hidden', 'Ẩn (chỉ thấy khi bật ¶)')}
          </div>
        </>
      ) : (
        <>
          <div className="bd-lab">Khoảng cách ký tự</div>
          <div className="form-grid">
            <label className="field">Tỉ lệ ngang (%)<select value={f.scale} onChange={(e) => u({ scale: +e.target.value })}>{[200, 150, 100, 90, 80, 66, 50, 33].map((x) => <option key={x} value={x}>{x}%</option>)}</select></label>
            <span />
            <label className="field">Giãn cách<select value={f.spacing} onChange={(e) => u({ spacing: e.target.value as FontSpec['spacing'] })}><option value="normal">Bình thường</option><option value="expanded">Giãn rộng</option><option value="condensed">Thu hẹp</option></select></label>
            <label className="field">Bằng (pt)<input type="number" step={0.1} min={0} disabled={f.spacing === 'normal'} value={f.spacingBy} onChange={(e) => u({ spacingBy: +e.target.value })} /></label>
            <label className="field">Vị trí<select value={f.position} onChange={(e) => u({ position: e.target.value as FontSpec['position'] })}><option value="normal">Bình thường</option><option value="raised">Nâng lên</option><option value="lowered">Hạ xuống</option></select></label>
            <label className="field">Bằng (pt)<input type="number" step={0.5} min={0} disabled={f.position === 'normal'} value={f.positionBy} onChange={(e) => u({ positionBy: +e.target.value })} /></label>
            <label className="check"><input type="checkbox" checked={f.kern} onChange={(e) => u({ kern: e.target.checked })} /> Co giãn cặp chữ (kerning) từ</label>
            <label className="field">cỡ (pt)<input type="number" min={1} disabled={!f.kern} value={f.kernFrom} onChange={(e) => u({ kernFrom: +e.target.value })} /></label>
          </div>
          <div className="bd-lab">Tính năng OpenType</div>
          <div className="form-grid">
            <label className="field">Chữ ghép<select value={f.liga} onChange={(e) => u({ liga: e.target.value as FontSpec['liga'] })}><option value="none">Không</option><option value="standard">Chuẩn</option><option value="contextual">Chuẩn và theo ngữ cảnh</option><option value="all">Tất cả</option></select></label>
            <label className="field">Độ rộng chữ số<select value={f.numSpacing} onChange={(e) => u({ numSpacing: e.target.value as FontSpec['numSpacing'] })}><option value="default">Mặc định</option><option value="proportional">Tỉ lệ</option><option value="tabular">Bằng nhau (dạng bảng)</option></select></label>
            <label className="field">Kiểu chữ số<select value={f.numForms} onChange={(e) => u({ numForms: e.target.value as FontSpec['numForms'] })}><option value="default">Mặc định</option><option value="lining">Thẳng hàng</option><option value="oldstyle">Kiểu cổ</option></select></label>
            <label className="field">Bộ kiểu dáng<select value={f.ss} onChange={(e) => u({ ss: +e.target.value })}><option value={0}>Mặc định</option>{Array.from({ length: 20 }, (_, i) => <option key={i} value={i + 1}>Bộ {i + 1}</option>)}</select></label>
          </div>
          <div className="muted small">Chữ ghép, kiểu chữ số và bộ kiểu dáng chỉ có tác dụng với phông hỗ trợ OpenType.</div>
        </>
      )}
      <div className="bd-lab">Xem trước</div>
      <div className="fd-prev"><span style={fontCss(f)}>{f.hidden ? '(chữ ẩn) ' : ''}{f.family} – Tiếng Việt có dấu AaBb 123</span></div>
      {fx && <TextEffectsDialog value={f.fx} onClose={() => setFx(false)} onApply={(v) => { u({ fx: v }); setFx(false); }} />}
      {def && (
        <Dialog title="Đặt làm mặc định" onClose={() => setDef(false)} width={420} footer={<button className="btn" onClick={() => setDef(false)}>Hủy</button>}>
          <p>Đặt {f.family}, {String(f.size).replace('.', ',')} pt làm phông mặc định cho:</p>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
            <button className="btn" onClick={() => { p.onDefault(f, 'doc'); setDef(false); }}>Chỉ tài liệu này</button>
            <button className="btn primary" onClick={() => { p.onDefault(f, 'all'); setDef(false); }}>Mọi tài liệu mới</button>
          </div>
        </Dialog>
      )}
    </Dialog>
  );
}

function TextEffectsDialog(p: { value: FontSpec['fx']; onClose: () => void; onApply: (v: FontSpec['fx']) => void }) {
  const [v, setV] = useState(p.value);
  return (
    <Dialog title="Hiệu ứng văn bản" onClose={p.onClose} width={420} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(v)}>OK</button></>}>
      <div className="form-grid">
        <label className="check"><input type="checkbox" checked={v.shadow} onChange={(e) => setV({ ...v, shadow: e.target.checked })} /> Đổ bóng</label><span />
        <label className="check"><input type="checkbox" checked={v.outline} onChange={(e) => setV({ ...v, outline: e.target.checked })} /> Viền chữ</label>
        <label className="field">Màu viền<ColorField label="Màu viền chữ" value={v.outlineColor} onChange={(c) => setV({ ...v, outlineColor: c })} /></label>
        <label className="check"><input type="checkbox" checked={v.glow} onChange={(e) => setV({ ...v, glow: e.target.checked })} /> Phát sáng</label>
        <label className="field">Màu sáng<ColorField label="Màu sáng" value={v.glowColor} onChange={(c) => setV({ ...v, glowColor: c })} /></label>
        <label className="check"><input type="checkbox" checked={v.reflect} onChange={(e) => setV({ ...v, reflect: e.target.checked })} /> Phản chiếu</label>
      </div>
    </Dialog>
  );
}

/* ======== Hộp thoại Đoạn văn ======== */
export type ParaSpec = {
  align: string; outline: number; collapsed: boolean; left: number; right: number; mirror: boolean; special: 'none' | 'first' | 'hanging'; by: number;
  before: number; after: number; ls: 'single' | '1.5' | 'double' | 'atleast' | 'exact' | 'multiple'; at: number; noSpaceSame: boolean;
  widow: boolean; keep: boolean; keepLines: boolean; pbb: boolean; noLn: boolean; noHyph: boolean;
};
/** Khoảng cách trước đoạn thật của đoạn: đoạn bị chia trang đẩy sang trang sau (data-push) mang lề trên tạm = khoảng đệm tới đầu
 *  trang → gỡ tạm khoảng đệm để đọc lề gốc (theo kiểu/CSS), rồi trả lại ngay */
/** vùng soạn thảo → bộ theo dõi sửa đổi: việc đo gỡ/trả thuộc tính ngay trong hàm không được tính là đoạn vừa bị sửa
 *  (nếu tính, phím gõ kế tiếp phải chia trang lại cả tài liệu) */
export const DOM_WATCH = new WeakMap<Element, { flush: () => void; skip: () => void }>();
export function ownMarginTop(b: HTMLElement): number {
  if (b.dataset.push === undefined) return parseFloat(getComputedStyle(b).marginTop) || 0;
  const ed = b.closest('.ed'), w = ed ? DOM_WATCH.get(ed) : undefined; w?.flush();
  const cur = b.style.marginTop, push = b.dataset.push;
  b.style.marginTop = b.dataset.omt ?? ''; delete b.dataset.push;
  const v = parseFloat(getComputedStyle(b).marginTop) || 0;
  b.dataset.push = push; b.style.marginTop = cur;
  w?.skip();
  return v;
}
export function readPara(b: HTMLElement | undefined, MM: number): ParaSpec {
  const cs = b ? getComputedStyle(b) : null;
  const ti = cs ? parseFloat(cs.textIndent) : 0;
  const lh = b?.style.lineHeight ?? '';
  const lhf = (cs && parseFloat(cs.getPropertyValue('--lhf'))) || DEFAULT_LHF;
  let lw = lhWord(lh, lhf); // bội số theo Word (1 = dòng đơn)
  const least0 = lh.match(/^max\(\s*[\d.]+em\s*,\s*([\d.]+)(pt|px)\s*\)$/); // trình duyệt ghi lại 24pt thành 32px
  const least = least0 ? [least0[0], String(+least0[1] * (least0[2] === 'px' ? 0.75 : 1))] : null;
  // đoạn không đặt giãn dòng riêng: lấy theo kiểu / mặc định tài liệu (vd. Normal của Word 1,15) như hộp Đoạn văn của Word,
  // không hiện số cố định của P.Office
  if (lw === null && !least && !lh.endsWith('pt') && cs) {
    const px = parseFloat(cs.lineHeight), fs = parseFloat(cs.fontSize);
    if (px > 0 && fs > 0) lw = Math.round((px / (fs * lhf)) * 100) / 100;
  }
  // mục danh sách (li): số/dấu nằm trong lề đệm của ol/ul → như Word: Trái = chỗ đặt số, Treo = khoảng từ số tới chữ
  const li = b?.tagName === 'LI' && cs ? liGeo(b) : null;
  return {
    align: cs?.textAlign === 'start' ? 'left' : cs?.textAlign ?? 'left',
    outline: b ? (/^H[1-3]$/.test(b.tagName) ? +b.tagName[1] : +(b.dataset.outline ?? 0)) : 0,
    collapsed: b?.dataset.collapsed === '1',
    // "Thụt lề trái" theo hộp thoại Word = vị trí dòng đầu khi thụt treo (lề trái DOCX/CSS trừ khoảng treo)
    left: li ? +(li.num / MM / 10).toFixed(2) : cs ? +((parseFloat(cs.marginLeft) + borderOut(b!, 'left') + (ti < -0.5 ? ti : 0)) / MM / 10).toFixed(2) : 0,
    right: cs ? +((parseFloat(cs.marginRight) + borderOut(b!, 'right')) / MM / 10).toFixed(2) : 0,
    mirror: b?.dataset.mirror === '1',
    special: li ? (li.text - li.num > li.numW + 8 ? 'hanging' : 'none') : ti > 0.5 ? 'first' : ti < -0.5 ? 'hanging' : 'none',
    by: li ? +((li.text - li.num > li.numW + 8 ? li.text - li.num : 1.27 * MM * 10) / MM / 10).toFixed(2) : ti ? +(Math.abs(ti) / MM / 10).toFixed(2) : 1.27,
    before: b && cs ? Math.round((ownMarginTop(b) * 72) / 96) : 0,
    after: cs ? Math.round((parseFloat(cs.marginBottom) * 72) / 96) : 6,
    ls: lw === 1 ? 'single' : lw === 1.5 ? '1.5' : lw === 2 ? 'double' : least ? 'atleast' : lh.endsWith('pt') ? 'exact' : 'multiple',
    at: lw ?? (least ? +least[1] : lh.endsWith('pt') ? parseFloat(lh) : 1.25),
    noSpaceSame: b?.dataset.ctx === '1',
    widow: b?.dataset.widow !== '0', keep: b?.dataset.keep === '1', keepLines: b?.dataset.keeplines !== '0', pbb: b?.dataset.pbb === '1',
    noLn: b?.dataset.noln === '1', noHyph: b?.dataset.nohyph === '1',
  };
}
/** Độ rộng dấu đầu dòng/số của kiểu ở đoạn chỉnh riêng thụt lề: dấu rộng bằng khoảng treo để chữ thẳng lề trái.
    cm = undefined: theo kiểu */
export function setHang(b: HTMLElement, cm: number | undefined) {
  if (cm === undefined) { b.style.removeProperty('--hang'); b.style.removeProperty('--hgap'); return; }
  b.style.setProperty('--hang', cm > 0 ? cm + 'cm' : '0px');
  b.style.setProperty('--hgap', cm > 0 ? '0px' : '.4em');
}
/** vị trí (px, tính từ mép trái ol/ul) của số và của chữ trong một mục danh sách; numW = bề rộng số/dấu */
/** mép trái ol/ul so với lề trái vùng chữ (px bố cục) – danh sách lồng nằm lùi vào */
function listOff(li: HTMLElement) {
  const ed = li.closest('.ed') as HTMLElement | null; if (!ed) return 0;
  const er = ed.getBoundingClientRect(), z = er.width / (ed.offsetWidth || 1) || 1;
  return (li.parentElement!.getBoundingClientRect().left - er.left) / z - (parseFloat(getComputedStyle(ed).paddingLeft) || 0);
}
/** vị trí số và chữ của mục danh sách (px, tính từ lề trái vùng chữ) */
export function liGeo(li: HTMLElement) {
  const off = listOff(li);
  const pad = parseFloat(getComputedStyle(li.parentElement!).paddingLeft) || 0;
  const ml = parseFloat(getComputedStyle(li).marginLeft) || 0;
  const bs = getComputedStyle(li, '::before');
  const numW = bs.content && bs.content !== 'none' && bs.content !== 'normal' ? parseFloat(bs.width) || 0 : parseFloat(getComputedStyle(li).fontSize) * 0.8;
  const text = off + pad + ml;
  // mục đọc từ tệp Word (data-wi): số nằm trong dòng đầu, chỗ đặt số do thụt dòng đầu
  if (li.dataset.wi) return { pad, off, text, numW, num: Math.max(0, text + (parseFloat(getComputedStyle(li).textIndent) || 0)) };
  const nh = parseFloat(li.style.getPropertyValue('--nh'));
  return { pad, off, text, numW, num: Math.max(0, text - (isFinite(nh) ? nh : 6 + numW)) };
}
/** đặt mục danh sách: số bắt đầu ở numPx, chữ ở textPx (px tính từ mép trái ol/ul) – số không còn dính sát chữ theo mặc định */
export function setLiGeo(li: HTMLElement, numPx: number, textPx: number) {
  const pad = parseFloat(getComputedStyle(li.parentElement!).paddingLeft) || 0;
  li.style.marginLeft = +(textPx - listOff(li) - pad).toFixed(2) + 'px';
  li.style.setProperty('--nh', +Math.max(0, textPx - numPx).toFixed(2) + 'px');
  // vị trí thật để lưu DOCX (w:ind của đoạn danh sách, twip)
  li.dataset.lt = String(Math.round(textPx * 15)); li.dataset.lh = String(Math.round(Math.max(0, textPx - numPx) * 15));
  if (li.dataset.wi) { li.style.textIndent = +(numPx - textPx).toFixed(2) + 'px'; li.style.removeProperty('--nh'); li.style.setProperty('--wt', +Math.max(0, textPx - numPx).toFixed(2) + 'px'); return; }
  li.style.textIndent = '';
}
/** keys: những mục người dùng vừa đổi trong hộp Đoạn văn. Chỉ các mục đó được đặt lên đoạn, mục khác của từng đoạn giữ nguyên (chọn cả bảng có ô
    căn giữa, ô căn trái rồi đổi giãn dòng thì căn lề không được đổi theo). */
export function applyPara(b: HTMLElement, st0: ParaSpec, MM: number, keys: Iterable<keyof ParaSpec>, own?: ParaSpec) {
  const k = new Set(keys), ds = b.dataset; if (!k.size) return;
  const has = (...x: (keyof ParaSpec)[]) => x.some((q) => k.has(q));
  if (k.has('align')) b.style.textAlign = st0.align;
  if (has('left', 'special', 'by')) {
    const st = { ...(own ?? readPara(b, MM)) }; for (const q of ['left', 'special', 'by'] as const) if (k.has(q)) (st as Record<string, unknown>)[q] = st0[q];
    const hang = st.special === 'hanging' ? st.by : 0;
    if (b.tagName === 'LI' && b.parentElement) {
      // như Word: Trái = chỗ đặt số; Treo = chữ cách chỗ số một khoảng; không treo = chữ ngay sau số
      const g = liGeo(b), L = st.left * 10 * MM;
      setLiGeo(b, L, st.special === 'hanging' ? L + st.by * 10 * MM : L + g.numW + 6);
    } else {
      b.style.marginLeft = +(st.left + hang).toFixed(3) + 'cm'; // lề trái như DOCX: chỗ chữ các dòng sau
      if (borderOut(b, 'left')) setIndent(b, 'left', (st.left + hang) * 10 * MM);
      b.style.textIndent = st.special === 'first' ? st.by + 'cm' : st.special === 'hanging' ? -st.by + 'cm' : '';
      setHang(b, st.special === 'hanging' ? st.by : st.special === 'first' ? 0 : undefined);
    }
    if (!borderOut(b, 'left')) b.style.paddingLeft = ''; // thụt treo như Word: dòng đầu lùi ra trái lề trái, không đệm thêm
  }
  if (k.has('right')) { b.style.marginRight = st0.right + 'cm'; if (borderOut(b, 'right')) setIndent(b, 'right', st0.right * 10 * MM); }
  if (ds.push !== undefined) { b.style.marginTop = ds.omt ?? ''; delete ds.push; delete ds.omt; } // chia trang tính lại khoảng đẩy theo lề mới
  if (k.has('before')) b.style.marginTop = st0.before + 'pt';
  if (k.has('after')) b.style.marginBottom = st0.after + 'pt';
  if (has('ls', 'at')) b.style.lineHeight = st0.ls === 'single' ? lhCss(1) : st0.ls === '1.5' ? lhCss(1.5) : st0.ls === 'double' ? lhCss(2) : st0.ls === 'exact' ? st0.at + 'pt' : st0.ls === 'atleast' ? `max(1.15em, ${st0.at}pt)` : lhCss(st0.at);
  if (k.has('noHyph')) { b.style.hyphens = st0.noHyph ? 'manual' : ''; ds.nohyph = st0.noHyph ? '1' : ''; }
  if (k.has('widow')) ds.widow = st0.widow ? '1' : '0';
  if (k.has('keep')) ds.keep = st0.keep ? '1' : '0';
  if (k.has('keepLines')) ds.keeplines = st0.keepLines ? '1' : '0';
  if (k.has('pbb')) ds.pbb = st0.pbb ? '1' : '0';
  if (k.has('noSpaceSame')) ds.ctx = st0.noSpaceSame ? '1' : '';
  if (k.has('mirror')) ds.mirror = st0.mirror ? '1' : '';
  if (k.has('noLn')) ds.noln = st0.noLn ? '1' : '';
  if (k.has('outline') && !/^H[1-3]$/.test(b.tagName)) { if (st0.outline) ds.outline = String(st0.outline); else { delete ds.outline; ds.collapsed = ''; } }
  if (k.has('collapsed')) ds.collapsed = st0.collapsed && (st0.outline || /^H[1-3]$/.test(b.tagName)) ? '1' : '';
}
/** Áp lên nhiều đoạn: đọc hết rồi mới ghi (đọc xen ghi thì tài liệu dài bị tính lại bố cục từng đoạn) */
export function applyParas(blocks: HTMLElement[], st: ParaSpec, MM: number, keys: Set<keyof ParaSpec>) {
  const ind = keys.has('left') || keys.has('special') || keys.has('by');
  const own = ind ? blocks.map((b) => readPara(b, MM)) : [];
  blocks.forEach((b, i) => applyPara(b, st, MM, keys, own[i]));
}
/** các mục mà những đoạn đang chọn có giá trị khác nhau: hộp thoại để trống như Word */
function mixedOf(blocks: HTMLElement[], first: ParaSpec, MM: number): Set<keyof ParaSpec> {
  const m = new Set<keyof ParaSpec>(), step = Math.max(1, Math.ceil(blocks.length / 600));
  for (let i = 1; i < blocks.length; i += step) {
    const v = readPara(blocks[i], MM);
    for (const k of Object.keys(first) as (keyof ParaSpec)[]) if (typeof v[k] === 'number' ? Math.abs((v[k] as number) - (first[k] as number)) > 0.011 : v[k] !== first[k]) m.add(k);
  }
  if (m.has('ls')) m.add('at'); if (m.has('special')) m.add('by');
  return m;
}
const LS: [ParaSpec['ls'], string][] = [['single', 'Một dòng'], ['1.5', '1,5 dòng'], ['double', 'Hai dòng'], ['atleast', 'Ít nhất'], ['exact', 'Chính xác'], ['multiple', 'Bội số']];

export function ParaDialog(p: { blocks: HTMLElement[]; /** mục con của danh sách đang chọn: nhận mọi mục trừ thụt lề (thụt của mục cha đã kéo theo) */ subs?: HTMLElement[]; MM: number; onClose: () => void; onDone: () => void; onDefault: (st: ParaSpec, scope: 'doc' | 'all') => void; onTabs: () => void }) {
  const [st, setSt] = useState<ParaSpec>(() => readPara(p.blocks[0], p.MM));
  const [tab, setTab] = useState<'i' | 'b'>('i');
  const [def, setDef] = useState(false);
  const [mix, setMix] = useState(() => mixedOf(p.blocks, st, p.MM));
  const [keys] = useState(() => new Set<keyof ParaSpec>());
  const u = (patch: Partial<ParaSpec>) => {
    const ks = Object.keys(patch) as (keyof ParaSpec)[]; ks.forEach((k) => keys.add(k));
    if (ks.some((k) => mix.has(k))) setMix(new Set([...mix].filter((k) => !ks.includes(k))));
    setSt((o) => ({ ...o, ...patch }));
  };
  const num = (k: 'left' | 'right' | 'by' | 'before' | 'after' | 'at') => ({ value: mix.has(k) ? '' : st[k], onChange: (e: { target: { value: string } }) => { if (e.target.value !== '' || !mix.has(k)) u({ [k]: +e.target.value }); } });
  const isHead = !!p.blocks[0] && /^H[1-3]$/.test(p.blocks[0].tagName);
  const ck = (k: keyof ParaSpec, label: string) => <label className="check"><input type="checkbox" ref={(el) => { if (el) el.indeterminate = mix.has(k); }} checked={!!st[k] && !mix.has(k)} onChange={(e) => u({ [k]: e.target.checked } as Partial<ParaSpec>)} /> {label}</label>;
  const lhPrev = DEFAULT_LHF * (st.ls === 'single' ? 1 : st.ls === '1.5' ? 1.5 : st.ls === 'double' ? 2 : st.ls === 'multiple' ? st.at : Math.max(1, st.at / 11));
  return (
    <Dialog title="Đoạn văn" onClose={p.onClose} width={600} footer={<>
      <button className="btn" onClick={p.onTabs}>Tab…</button>
      <button className="btn" onClick={() => setDef(true)}>Đặt làm mặc định</button>
      <span style={{ flex: 1 }} />
      <button className="btn" onClick={p.onClose}>Hủy</button>
      <button className="btn primary" onClick={() => { applyParas(p.blocks, st, p.MM, keys); if (p.subs?.length) applyParas(p.subs, st, p.MM, new Set([...keys].filter((k) => !['left', 'right', 'special', 'by', 'mirror'].includes(k)))); p.onDone(); }}>OK</button></>}>
      {!p.blocks.length && <div className="group-note">Đặt con trỏ vào đoạn văn trước khi mở hộp thoại.</div>}
      <div className="seg">
        <button className={tab === 'i' ? 'on' : ''} onClick={() => setTab('i')}>Thụt lề và giãn cách</button>
        <button className={tab === 'b' ? 'on' : ''} onClick={() => setTab('b')}>Ngắt dòng và trang</button>
      </div>
      {tab === 'i' ? (
        <>
          <div className="bd-lab">Chung</div>
          <div className="form-grid three">
            <label className="field">Căn lề<VisualSelect value={mix.has('align') ? '' : st.align} onChange={(v) => u({ align: v })} options={[{ value: 'left', label: 'Trái', icon: <AlignLeft size={16} /> }, { value: 'center', label: 'Giữa', icon: <AlignCenter size={16} /> }, { value: 'right', label: 'Phải', icon: <AlignRight size={16} /> }, { value: 'justify', label: 'Đều hai bên', icon: <AlignJustify size={16} /> }]} /></label>
            <label className="field">Cấp dàn ý<select value={mix.has('outline') ? '' : st.outline} disabled={isHead} onChange={(e) => u({ outline: +e.target.value })}>{mix.has('outline') && <option value="" hidden />}<option value={0}>Văn bản thường</option>{Array.from({ length: 9 }, (_, i) => <option key={i} value={i + 1}>Cấp {i + 1}</option>)}</select></label>
            <label className="check" style={{ alignSelf: 'end' }}><input type="checkbox" disabled={!st.outline} checked={st.collapsed} onChange={(e) => u({ collapsed: e.target.checked })} /> Thu gọn khi mở</label>
          </div>
          <div className="bd-lab">Thụt lề</div>
          <div className="form-grid three">
            <label className="field">{st.mirror ? 'Trong' : 'Trái'} (cm)<input type="number" step={0.25} {...num('left')} /></label>
            <label className="field">Đặc biệt<VisualSelect value={mix.has('special') ? '' : st.special} onChange={(v) => { if (v) u(v === 'none' ? { special: v } : { special: v, by: mix.has('by') ? 1.27 : st.by }); }} options={([['none', '(không)'], ['first', 'Dòng đầu'], ['hanging', 'Treo']] as const).map(([v, l]) => ({ value: v as ParaSpec['special'] | '', label: l, icon: specialIcon(v) }))} /></label>
            <label className="field">Bằng (cm)<input type="number" step={0.01} disabled={mix.has('special') || st.special === 'none'} {...num('by')} /></label>
            <label className="field">{st.mirror ? 'Ngoài' : 'Phải'} (cm)<input type="number" step={0.25} {...num('right')} /></label>
            {ck('mirror', 'Thụt lề đối xứng')}
          </div>
          <div className="bd-lab">Giãn cách</div>
          <div className="form-grid three">
            <label className="field">Trước (pt)<input type="number" step={6} min={0} {...num('before')} /></label>
            <label className="field">Giãn dòng<VisualSelect value={mix.has('ls') ? '' : st.ls} onChange={(ls) => { if (ls) u({ ls, at: ls === 'exact' || ls === 'atleast' ? 18 : ls === 'multiple' ? 1.15 : st.at }); }} options={LS.map(([k, l]) => ({ value: k as ParaSpec['ls'] | '', label: l, icon: lsOptIcon(k) }))} /></label>
            <label className="field">Giá trị{st.ls === 'exact' || st.ls === 'atleast' ? ' (pt)' : ''}<input type="number" step={st.ls === 'multiple' ? 0.05 : 1} disabled={mix.has('ls') || ['single', '1.5', 'double'].includes(st.ls)} {...num('at')} /></label>
            <label className="field">Sau (pt)<input type="number" step={6} min={0} {...num('after')} /></label>
            <div style={{ gridColumn: 'span 2', alignSelf: 'end' }}>{ck('noSpaceSame', 'Không thêm khoảng cách giữa các đoạn cùng kiểu')}</div>
          </div>
        </>
      ) : (
        <div className="form-grid one">
          <div className="bd-lab">Phân trang</div>
          {ck('widow', 'Kiểm soát dòng mồ côi/góa (giữ tối thiểu 2 dòng)')}
          {ck('keep', 'Giữ với đoạn sau (tiêu đề không nằm lẻ cuối trang)')}
          {ck('keepLines', 'Giữ các dòng cùng nhau (không cắt đôi đoạn)')}
          {ck('pbb', 'Ngắt trang trước đoạn')}
          <div className="bd-lab">Ngoại lệ định dạng</div>
          {ck('noLn', 'Không đánh số dòng đoạn này')}
          {ck('noHyph', 'Không gạch nối')}
        </div>
      )}
      <div className="bd-lab">Xem trước</div>
      <div className="pd-prev">
        <div className="pd-gray">Đoạn trước đoạn trước đoạn trước đoạn trước đoạn trước đoạn trước đoạn trước đoạn trước.</div>
        <div style={{ textAlign: st.align as CSSProperties['textAlign'], marginLeft: st.left * 6, marginRight: st.right * 6, textIndent: st.special === 'first' ? st.by * 6 : st.special === 'hanging' ? -st.by * 6 : 0, paddingLeft: st.special === 'hanging' ? st.by * 6 : 0, marginTop: st.before / 2, marginBottom: st.after / 2, lineHeight: lhPrev }}>
          Đoạn văn mẫu đang chỉnh: thụt lề, giãn dòng và căn lề hiển thị đúng như khi áp dụng. Đoạn văn mẫu đang chỉnh: thụt lề, giãn dòng và căn lề hiển thị đúng như khi áp dụng.
        </div>
        <div className="pd-gray">Đoạn sau đoạn sau đoạn sau đoạn sau đoạn sau đoạn sau đoạn sau đoạn sau đoạn sau.</div>
      </div>
      {def && (
        <Dialog title="Đặt làm mặc định" onClose={() => setDef(false)} width={420} footer={<button className="btn" onClick={() => setDef(false)}>Hủy</button>}>
          <p>Dùng thụt lề và giãn cách này làm mặc định cho đoạn văn thường:</p>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
            <button className="btn" onClick={() => { p.onDefault(st, 'doc'); setDef(false); }}>Chỉ tài liệu này</button>
            <button className="btn primary" onClick={() => { p.onDefault(st, 'all'); setDef(false); }}>Mọi tài liệu mới</button>
          </div>
        </Dialog>
      )}
    </Dialog>
  );
}

/* ======== Hộp thoại Tab: điểm dừng có dẫn chấm / gạch cho biểu mẫu ======== */
export type TabStop = { pos: number; align: 'left' | 'center' | 'right'; leader: 'none' | 'dots' | 'dash' | 'line' };
export function TabsDialog(p: { init: TabStop[]; onClose: () => void; onApply: (t: TabStop[]) => void }) {
  const [list, setList] = useState<TabStop[]>(p.init);
  const [cur, setCur] = useState<TabStop>({ pos: 16, align: 'left', leader: 'dots' });
  return (
    <Dialog title="Tab" onClose={p.onClose} width={480} footer={<><button className="btn" onClick={() => setList([])}>Xóa tất cả</button><span style={{ flex: 1 }} /><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(list)}>OK</button></>}>
      <div className="form-grid three">
        <label className="field">Vị trí điểm dừng (cm)<input type="number" step={0.25} value={cur.pos} onChange={(e) => setCur({ ...cur, pos: +e.target.value })} /></label>
        <label className="field">Căn<VisualSelect value={cur.align} onChange={(v) => setCur({ ...cur, align: v })} options={([['left', 'Trái'], ['center', 'Giữa'], ['right', 'Phải']] as [TabStop['align'], string][]).map(([v, l]) => ({ value: v, label: l, icon: tabAlignIcon(v) }))} /></label>
        <label className="field">Dẫn<VisualSelect value={cur.leader} onChange={(v) => setCur({ ...cur, leader: v })} options={([['none', '(không)'], ['dots', '. . . . . .'], ['dash', '- - - - - -'], ['line', '______']] as [TabStop['leader'], string][]).map(([v, l]) => ({ value: v, label: l, icon: leaderIcon(v) }))} /></label>
      </div>
      <button className="btn" onClick={() => setList([...list.filter((x) => Math.abs(x.pos - cur.pos) > 0.005), cur].sort((a, b) => a.pos - b.pos))}>Đặt điểm dừng</button>
      <div className="tab-list">{list.map((t) => <div key={t.pos}>{String(Math.round(t.pos * 100) / 100).replace('.', ',')} cm · {t.align === 'left' ? 'Trái' : t.align === 'center' ? 'Giữa' : 'Phải'} · {t.leader === 'none' ? 'không dẫn' : t.leader === 'dots' ? 'dẫn chấm' : t.leader === 'dash' ? 'dẫn gạch' : 'gạch liền'} <button className="link-btn" onClick={() => setList(list.filter((x) => x !== t))}>Xóa</button></div>)}{!list.length && <span className="muted small">Chưa có điểm dừng. Mặc định mỗi 1,27 cm.</span>}</div>
      <div className="muted small">Nhấn Tab trong đoạn để nhảy tới điểm dừng kế tiếp; phần trống được điền dấu dẫn, rất tiện cho mẫu đơn “Họ và tên: . . . . . .”.</div>
    </Dialog>
  );
}

/* ======== Đánh số ======== */
export type NumFmt = { id: string; style: string; before: string; after: string; bold: boolean; color: string; align: 'left' | 'center' | 'right' };
export const NUM_LIB: NumFmt[] = [
  { id: 'n1', style: 'decimal', before: '', after: '.', bold: false, color: '', align: 'left' },
  { id: 'n2', style: 'decimal', before: '', after: ')', bold: false, color: '', align: 'left' },
  { id: 'n3', style: 'upper-roman', before: '', after: '.', bold: false, color: '', align: 'right' },
  { id: 'n4', style: 'upper-alpha', before: '', after: '.', bold: false, color: '', align: 'left' },
  { id: 'n5', style: 'lower-alpha', before: '', after: ')', bold: false, color: '', align: 'left' },
  { id: 'n6', style: 'lower-alpha', before: '', after: '.', bold: false, color: '', align: 'left' },
  { id: 'n7', style: 'lower-roman', before: '', after: '.', bold: false, color: '', align: 'right' },
  { id: 'n8', style: 'decimal-leading-zero', before: '', after: '.', bold: false, color: '', align: 'left' },
  { id: 'n9', style: 'decimal', before: 'Điều ', after: '.', bold: true, color: '', align: 'left' },
  { id: 'n10', style: 'decimal', before: 'Câu ', after: ':', bold: true, color: '', align: 'left' },
  { id: 'n11', style: 'decimal', before: '(', after: ')', bold: false, color: '', align: 'left' },
];
export const NUM_STYLES: [string, string][] = [['decimal', '1, 2, 3'], ['decimal-leading-zero', '01, 02, 03'], ['upper-roman', 'I, II, III'], ['lower-roman', 'i, ii, iii'], ['upper-alpha', 'A, B, C'], ['lower-alpha', 'a, b, c']];
const sample = (style: string, n: number) => {
  if (style === 'decimal-leading-zero') return String(n).padStart(2, '0');
  if (style.endsWith('roman')) { const r = ['', 'I', 'II', 'III', 'IV', 'V'][n]; return style.startsWith('upper') ? r : r.toLowerCase(); }
  if (style.endsWith('alpha')) { const a = 'ABCDE'[n - 1]; return style.startsWith('upper') ? a : a.toLowerCase(); }
  return String(n);
};
export const numLabel = (f: NumFmt, n: number) => `${f.before}${sample(f.style, n)}${f.after}`;
const cssStr = (s: string) => '"' + s.replace(/\\/g, '\\\\').replace(/"/g, '\\"') + '"';
/** CSS cho các mẫu số đang dùng (mỗi mẫu một quy tắc), và cho đánh số cột STT trong bảng. */
export function numCss(fmts: NumFmt[]) {
  return fmts.map((f) => `.ed ol[data-nf="${f.id}"]{list-style:none;counter-reset:pli var(--start,0);padding-left:${Math.max(28, 14 + (f.before.length + 3) * 7)}px}
.ed ol[data-nf="${f.id}"]>li{counter-increment:pli;position:relative}
.ed ol[data-nf="${f.id}"]>li::before{content:${cssStr(f.before)} counter(pli,${f.style}) ${cssStr(f.after)};position:absolute;right:calc(100% + 6px);white-space:nowrap;text-align:${f.align};min-width:22px;${f.bold ? 'font-weight:700;' : ''}${f.color ? `color:${f.color};` : ''}}
.ed ol[data-nf="${f.id}"]:not([data-num]){padding-left:48px}
.ed ol[data-nf="${f.id}"]:not([data-num])>li::before{${f.align === 'right' ? 'right:calc(100% + 24px)' : 'right:100%;white-space:pre'};min-width:${f.align === 'right' ? 0 : 24}px}`).join('\n');
}
export function NumberPreview({ f }: { f: NumFmt }) {
  return <span className="num-prev">{[1, 2, 3].map((n) => <span key={n}><b style={{ fontWeight: f.bold ? 700 : 400, color: f.color || undefined }}>{numLabel(f, n)}</b><i /></span>)}</span>;
}
export function NumFormatDialog(p: { onClose: () => void; onApply: (f: NumFmt) => void }) {
  const [f, setF] = useState<NumFmt>({ id: 'c' + Date.now(), style: 'decimal', before: 'Điều ', after: '.', bold: true, color: '', align: 'left' });
  return (
    <Dialog title="Định dạng số mới" onClose={p.onClose} width={440} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(f)}>OK</button></>}>
      <label className="field">Kiểu số<select value={f.style} onChange={(e) => setF({ ...f, style: e.target.value })}>{NUM_STYLES.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></label>
      <div className="form-grid">
        <label className="field">Chữ đứng trước số<input value={f.before} placeholder="vd: Điều , Câu " onChange={(e) => setF({ ...f, before: e.target.value })} /></label>
        <label className="field">Chữ đứng sau số<input value={f.after} placeholder="vd: . : )" onChange={(e) => setF({ ...f, after: e.target.value })} /></label>
        <label className="check"><input type="checkbox" checked={f.bold} onChange={(e) => setF({ ...f, bold: e.target.checked })} /> Số in đậm</label>
        <label className="field">Màu số<ColorField label="Màu số" value={f.color || '#000000'} onChange={(c) => setF({ ...f, color: c })} /></label>
        <label className="field">Căn số<select value={f.align} onChange={(e) => setF({ ...f, align: e.target.value as NumFmt['align'] })}><option value="left">Trái</option><option value="center">Giữa</option><option value="right">Phải</option></select></label>
      </div>
      <div className="bd-lab">Xem trước</div>
      <div className="fd-prev" style={{ textAlign: 'left' }}>{[1, 2, 3].map((n) => <div key={n}><b style={{ fontWeight: f.bold ? 700 : 400, color: f.color || undefined }}>{numLabel(f, n)}</b> Nội dung mục {n}</div>)}</div>
    </Dialog>
  );
}
export function SetValueDialog(p: { onClose: () => void; onApply: (mode: 'new' | 'continue', value: number) => void }) {
  const [mode, setMode] = useState<'new' | 'continue'>('new');
  const [v, setV] = useState(1);
  return (
    <Dialog title="Đặt giá trị đánh số" onClose={p.onClose} width={380} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(mode, v)}>OK</button></>}>
      <label className="check"><input type="radio" checked={mode === 'new'} onChange={() => setMode('new')} /> Bắt đầu danh sách mới</label>
      <label className="check"><input type="radio" checked={mode === 'continue'} onChange={() => setMode('continue')} /> Tiếp tục từ danh sách phía trên</label>
      <label className="field">Đặt giá trị là<input type="number" min={0} disabled={mode !== 'new'} value={v} onChange={(e) => setV(+e.target.value)} style={{ width: 90 }} /></label>
    </Dialog>
  );
}

/* ======== Đánh số đề mục + mục lục tự động (cách đơn giản) ======== */
/** Mỗi cấp đề mục: kiểu số (kiểu CSS list-style), mẫu số kiểu Word ("%1.%2." – %k là số của cấp k), số bắt đầu */
/** at: từ lề trái đến số (cm); gap: từ số đến chữ đề mục (cm, như "Text indent" của Word; không đặt = một khoảng trắng) */
/** at: từ lề đến số (cm); gap: từ số đến chữ (thụt treo, cm); tab: sau số là dấu tab tới điểm dừng kế tiếp (không thụt treo) */
/** sz: cỡ chữ riêng của số (pt, w:sz ở cấp đánh số của Word) */
export type HeadLevel = { fmt: string; text: string; start: number; at?: number; gap?: number; tab?: boolean; sz?: number; suff?: 'nothing' };
export type HeadNumSpec = { id: string; name: string; lv: HeadLevel[] };
const HL = (fmt: string, text: string, start = 1): HeadLevel => ({ fmt, text, start });
export const HEAD_NUMS: HeadNumSpec[] = [
  { id: 'dec', name: '1. – 1.1. – 1.1.1.', lv: [HL('decimal', '%1.'), HL('decimal', '%1.%2.'), HL('decimal', '%1.%2.%3.')] },
  { id: 'roman-dec', name: 'I. – I.1. – I.1.1.', lv: [HL('upper-roman', '%1.'), HL('decimal', '%1.%2.'), HL('decimal', '%1.%2.%3.')] },
  { id: 'alpha-dec', name: 'A. – A.1. – A.1.1.', lv: [HL('upper-alpha', '%1.'), HL('decimal', '%1.%2.'), HL('decimal', '%1.%2.%3.')] },
  { id: 'roman', name: 'I. – 1. – a)', lv: [HL('upper-roman', '%1.'), HL('decimal', '%2.'), HL('lower-alpha', '%3)')] },
  { id: 'roman-sub', name: 'I. – 1. – 1.1.', lv: [HL('upper-roman', '%1.'), HL('decimal', '%2.'), HL('decimal', '%2.%3.')] },
  { id: 'chuong', name: 'Chương 1. – 1.1. – 1.1.1.', lv: [HL('decimal', 'Chương %1.'), HL('decimal', '%1.%2.'), HL('decimal', '%1.%2.%3.')] },
  { id: 'phan', name: 'Phần I. – 1. – 1.1.', lv: [HL('upper-roman', 'Phần %1.'), HL('decimal', '%2.'), HL('decimal', '%2.%3.')] },
  { id: 'paren', name: '1) – a) – i)', lv: [HL('decimal', '%1)'), HL('lower-alpha', '%2)'), HL('lower-roman', '%3)')] },
];
/** Số cấp đề mục tối đa (Heading 1–9 như Word) */
export const MAX_HEAD = 9;
/** Bổ sung cấp 4–9 theo kiểu của cấp 3 (mẫu cũ chỉ có 3 cấp) */
export function extendSpec(spec: HeadNumSpec): HeadNumSpec {
  if (spec.lv.length >= MAX_HEAD) return spec;
  const lv = [...spec.lv];
  const last = lv[lv.length - 1] ?? HL('decimal', '%1.');
  const parts = splitLevel(last.text, lv.length);
  for (let L = lv.length + 1; L <= MAX_HEAD; L++) lv.push(HL(parts.inherit ? last.fmt : last.fmt === 'lower-alpha' ? 'lower-roman' : 'decimal', joinLevel(L, parts)));
  return { ...spec, lv };
}
/** Bộ chọn CSS các đoạn đề mục cấp L: thẻ h1–h3 hoặc đoạn có cấp dàn ý (Heading 4–9, đề mục tự tạo) */
export const headSel = (L: number, pre = '') => `${pre}:is(${L <= 3 ? `h${L}${L === 1 ? ':not(.title)' : ''}:not([data-outline]), ` : ''}[data-outline="${L}"]:not([data-olp]))`;
/** Tất cả đề mục theo thứ tự tài liệu */
export const HEAD_QUERY = 'h1:not(.title),h2,h3,[data-outline]';
/** Cấp của đề mục (1–9) */
/** chữ của đề mục đưa vào mục lục, ngăn Dẫn hướng: bỏ chữ ẩn và số chú thích cuối trang như Word */
export const headText = (h: HTMLElement) => {
  // chữ trong hình vẽ neo ở đề mục không phải chữ của đề mục (ngăn Dẫn hướng, mục lục)
  if (!h.querySelector('.hid, .fnref, .wsh, .textbox, .chart')) return h.textContent ?? '';
  const c = h.cloneNode(true) as HTMLElement; c.querySelectorAll('.hid, .fnref, .wsh, .textbox, .chart').forEach((x) => x.remove()); return c.textContent ?? '';
};
export const headLevelOf = (h: HTMLElement) => (h.dataset.outline ? Math.max(1, Math.min(MAX_HEAD, +h.dataset.outline || 1)) : /^H\d$/.test(h.tagName) ? +h.tagName[1] : 1);
const romanOf = (n: number) => { let r = ''; for (const [v, t] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as [number, string][]) while (n >= v) { r += t; n -= v; } return r || '0'; };
const alphaOf = (n: number) => { let r = ''; while (n > 0) { n--; r = String.fromCharCode(65 + (n % 26)) + r; n = Math.floor(n / 26); } return r || '0'; };
export const fmtNumber = (n: number, f: string) => f === 'upper-roman' ? romanOf(n) : f === 'lower-roman' ? romanOf(n).toLowerCase() : f === 'upper-alpha' ? alphaOf(n) : f === 'lower-alpha' ? alphaOf(n).toLowerCase() : f === 'decimal-leading-zero' ? String(n).padStart(2, '0') : String(n);
/** Số của đề mục cấp level (1–9) theo bộ đếm từng cấp */
export const headLabel = (spec: HeadNumSpec, level: number, counts: number[]) => (spec.lv[level - 1]?.text ?? '').replace(/%(\d)/g, (_, k) => fmtNumber(counts[+k - 1] ?? 0, spec.lv[+k - 1]?.fmt ?? 'decimal'));
export function headNumCss(spec0: HeadNumSpec | null) {
  if (!spec0) return '';
  const spec = extendSpec(spec0);
  const S = '.hnum .body-ed ';
  const st = (i: number) => (spec.lv[i]?.start ?? 1) - 1;
  const resets = (from: number) => Array.from({ length: MAX_HEAD - from }, (_, k) => `hn${from + k + 1} ${st(from + k)}`).join(' ');
  const content = (L: number) => spec.lv[L - 1].text.split(/(%\d)/).filter(Boolean).map((t) => (/^%\d$/.test(t) ? `counter(hn${t[1]},${spec.lv[+t[1] - 1]?.fmt ?? 'decimal'})` : cssStr(t))).join(' ');
  const levels = Array.from({ length: MAX_HEAD }, (_, i) => i + 1);
  // vị trí số và chữ do người dùng đặt: thắng thụt lề của kiểu đề mục (bộ chọn mạnh hơn); chữ xuống dòng thẳng với chữ dòng đầu
  const pos = (L: number) => {
    const { at, gap, tab } = spec.lv[L - 1];
    if (tab) return ''; // thụt lề do kiểu đề mục đặt (đã nằm ở kiểu/đoạn)
    if (at === undefined && gap === undefined) return '';
    return `${headSel(L, ':root .hnum .body-ed.body-ed ')}{margin-left:${(at ?? 0) + (gap ?? 0)}cm;text-indent:${-(gap ?? 0)}cm}`;
  };
  const before = (L: number) => {
    const g = spec.lv[L - 1].gap;
    // --hnt: khoảng từ đầu số tới điểm dừng tab kế tiếp, stampHeadNums đo theo từng số
    // số có cỡ chữ riêng: hộp số không tham gia chiều cao dòng (line-height 0) – phần Word nới dòng do số lớn hơn chữ nằm ở quy tắc `grow`
    const sz = spec.lv[L - 1].sz, fz = sz ? `;font-size:${sz}pt;line-height:0` : '', box = fz;
    if (spec.lv[L - 1].tab) return `content:attr(data-hn);display:inline-block;min-width:var(--hnt, 0px);margin-right:0;text-indent:0;white-space:pre${box}`;
    return g === undefined ? `content:attr(data-hn)${spec.lv[L - 1].suff === 'nothing' ? '' : ' "\\00a0"'}${fz}` : `content:attr(data-hn);display:inline-block;min-width:var(--hnt, ${g}cm);box-sizing:border-box;padding-right:var(--hnp, .2em);margin-right:0;text-indent:0${box}`;
  };
  // Số lớn hơn chữ đề mục: Word nới dòng lên phía TRÊN, phần dưới đường gốc vẫn theo chữ (BC KTKT đo trên PDF Word: số cỡ 14 trong đề mục
  // cỡ 13 → dòng cao thêm 0,95 pt, khoảng tới đoạn sau không đổi). 0,95 là số đo ở giãn dòng 1,15; chưa có mẫu ở giãn dòng khác
  const grow = (L: number) => (spec.lv[L - 1].sz ? `${headSel(L, S)}[data-hn]{padding-top:max(0px, calc((${spec.lv[L - 1].sz}pt - 1em) * .95))}` : '');
  void resets; void content;
  // số đề mục do stampHeadNums tính sẵn (data-hn) – bộ đếm CSS sai khi đề mục cấp dưới nằm sau đề mục cấp trên mới
  // (Chromium giữ phạm vi bộ đếm của anh em trước: II.2 thay vì II.1), và ngăn Dẫn hướng/mục lục dùng cùng một số
  return levels.map((L) => `${headSel(L, S)}[data-hn]:not([data-hn=""])::before{${before(L)}}`).join('')
    + levels.map(pos).join('') + levels.map(grow).join('');
}
/** Trình duyệt bật danh sách trong đoạn có định dạng riêng tạo ra <p><ol>…</ol></p> (không hợp lệ): hộp Đoạn văn, thước, Thụt lề
    khi đó tác động lên đoạn bọc ngoài, số bị lùi vào. Như Word: mỗi mục danh sách là một đoạn → đưa danh sách ra ngoài,
    chuyển định dạng đoạn (căn lề, khoảng cách, giãn dòng) sang từng mục. */
export function unwrapListsInP(root: HTMLElement) {
  const found = root.querySelectorAll<HTMLElement>('p > ol, p > ul');
  if (!found.length) return;
  // dời nút làm trình duyệt đặt lại con trỏ → ghi nhớ rồi trả lại
  const sel = window.getSelection(); const r0 = sel?.rangeCount ? sel.getRangeAt(0) : null;
  const keep = r0 ? [r0.startContainer, r0.startOffset, r0.endContainer, r0.endOffset] as const : null;
  found.forEach((list) => {
    const p = list.parentElement as HTMLElement;
    if (!p.parentElement) return;
    const st = p.getAttribute('style');
    if (st) list.querySelectorAll<HTMLElement>(':scope > li').forEach((li) => {
      const tmp = document.createElement('p'); tmp.setAttribute('style', st);
      for (const k of ['text-align', 'margin-top', 'margin-bottom', 'line-height']) { const v = tmp.style.getPropertyValue(k); if (v && !li.style.getPropertyValue(k)) li.style.setProperty(k, v); }
    });
    // chữ trước/sau danh sách trong cùng đoạn giữ thành đoạn riêng
    const before = document.createElement('p'), after = document.createElement('p');
    if (st) { before.setAttribute('style', st); after.setAttribute('style', st); }
    let n = p.firstChild; while (n && n !== list) { const nx = n.nextSibling; before.appendChild(n); n = nx; }
    n = list.nextSibling; while (n) { const nx = n.nextSibling; after.appendChild(n); n = nx; }
    const has = (x: HTMLElement) => (x.textContent ?? '').trim() || x.querySelector('img, table, svg');
    if (has(before)) p.parentElement.insertBefore(before, p);
    p.parentElement.insertBefore(list, p);
    if (has(after)) p.parentElement.insertBefore(after, p);
    p.remove();
  });
  if (keep && sel && keep[0].isConnected && keep[2].isConnected) { try { const r = document.createRange(); r.setStart(keep[0], keep[1]); r.setEnd(keep[2], keep[3]); sel.removeAllRanges(); sel.addRange(r); } catch { /* bỏ qua */ } }
}
/** Ghi số đề mục (theo mẫu đang bật) vào data-hn của từng đề mục – CSS hiện số từ đây; tắt đánh số thì gỡ. */
export function stampHeadNums(ed: HTMLElement, spec: HeadNumSpec | null) {
  // đoạn kiểu thường chỉ đặt riêng cấp dàn ý (data-olp) không phải đề mục của kiểu Heading → không mang số đề mục (Word đánh số theo kiểu)
  const hs = Array.from(ed.querySelectorAll<HTMLElement>(HEAD_QUERY)).filter((h) => { if (h.dataset.olp === undefined && h.dataset.nonum === undefined) return true; if (h.dataset.hn !== undefined) delete h.dataset.hn; return false; });
  if (!spec) { hs.forEach((h) => { if (h.dataset.hn !== undefined) delete h.dataset.hn; }); return; }
  const nums = headNumbers(hs.map(headLevelOf), spec);
  // đề mục đã có số theo danh sách của kiểu Word (data-sn) → không chồng thêm số đề mục tự sinh
  hs.forEach((h, i) => { if (h.dataset.sn !== undefined) { if (h.dataset.hn !== undefined) delete h.dataset.hn; return; } if (h.dataset.hn !== nums[i]) h.dataset.hn = nums[i]; });
  // cấp "số rồi dấu tab" (không thụt treo): chữ bắt đầu ở điểm dừng tab đầu tiên sau số – điểm dừng của đoạn, hết thì theo bước tab mặc định
  const ext = extendSpec(spec);
  // cấp có thụt treo mà đoạn đặt điểm dừng tab TRƯỚC vị trí chữ (hoặc số dài quá vị trí chữ): Word cũng dừng ở điểm dừng đó (BC KTKT "I.1.")
  if (!ext.lv.some((l) => l.tab || l.gap)) return;
  const PX_CM = 96 / 2.54, dt = parseFloat(getComputedStyle(ed).getPropertyValue('--dtab')) || 48;
  const cv = (stampHeadNums as { cv?: CanvasRenderingContext2D | null }).cv ??= document.createElement('canvas').getContext('2d');
  hs.forEach((h, i) => {
    if (h.dataset.sn !== undefined) return; // số theo kiểu: stampSnTabs lo
    const lv = ext.lv[headLevelOf(h) - 1];
    let v = '';
    const hang = !lv?.tab && !!lv?.gap && !!h.dataset.tabs;
    if ((lv?.tab || hang) && h.dataset.hn && cv) {
      const cs = getComputedStyle(h);
      cv.font = `${cs.fontStyle} ${cs.fontWeight} ${lv.sz ? lv.sz + 'pt' : cs.fontSize} ${cs.fontFamily}`;
      if ('fontKerning' in cv) cv.fontKerning = (cs.fontKerning || 'none') as CanvasFontKerning; // như chữ vẽ trên trang, không tự co cặp chữ
      const x0 = (parseFloat(cs.marginLeft) || 0) + (parseFloat(cs.textIndent) || 0), end = x0 + cv.measureText(nums[i]).width;
      let stops: number[] = [];
      try { stops = (JSON.parse(h.dataset.tabs ?? '[]') as { pos: number }[]).map((t) => t.pos * PX_CM).filter((x) => x > end + 0.01); } catch { /* bỏ qua */ }
      const body = x0 + (lv.gap ?? 0) * PX_CM; if (hang && body > end + 0.01) stops.push(body);
      const T = stops.length ? Math.min(...stops) : (Math.floor(end / dt + 1e-6) + 1) * dt;
      if (!hang || Math.abs(T - body) > 0.3) v = (T - x0).toFixed(2) + 'px';
    }
    if ((h.style.getPropertyValue('--hnp') !== '') !== (hang && !!v)) { if (hang && v) h.style.setProperty('--hnp', '0px'); else h.style.removeProperty('--hnp'); }
    if (h.style.getPropertyValue('--hnt') !== v) { if (v) h.style.setProperty('--hnt', v); else h.style.removeProperty('--hnt'); }
  });
}
/** Số đề mục để in vào mục lục (khớp với mẫu đang bật). */
export function headNumbers(levels: number[], spec0: HeadNumSpec | null): string[] {
  const spec = spec0 ? extendSpec(spec0) : null;
  const c = Array.from({ length: MAX_HEAD }, (_, i) => (spec?.lv[i]?.start ?? 1) - 1);
  return levels.map((l) => {
    c[l - 1]++; for (let i = l; i < MAX_HEAD; i++) c[i] = (spec?.lv[i]?.start ?? 1) - 1;
    // cấp trên chưa có đề mục nào (vd. Heading 3 ngay dưới Heading 1): lấy số bắt đầu của cấp đó như Word (2.1.1, không phải 2.0.1)
    return spec ? headLabel(spec, l, c.map((n, i) => (i < l - 1 ? Math.max(n, spec.lv[i]?.start ?? 1) : n))) : '';
  });
}
/** Tách mẫu số của một cấp thành các ô của hộp thoại: chữ trước, kèm số cấp trên, dấu nối, chữ sau */
export function splitLevel(text: string, L: number) {
  const toks = [...text.matchAll(/%(\d)/g)];
  if (!toks.length) return { before: text, inherit: false, sep: '.', after: '' };
  const first = toks[0].index!, last = toks[toks.length - 1].index! + 2;
  const sep = toks.length > 1 ? text.slice(toks[0].index! + 2, toks[1].index!) : '.';
  return { before: text.slice(0, first), inherit: toks.length > 1, sep: sep || '.', after: text.slice(last) };
}
export const joinLevel = (L: number, o: { before: string; inherit: boolean; sep: string; after: string }) =>
  o.before + (o.inherit ? Array.from({ length: L }, (_, k) => '%' + (k + 1)).join(o.sep) : '%' + L) + o.after;

/** Hộp thoại Đánh số đề mục tự định nghĩa (như "Xác định danh sách nhiều cấp" của Word, đơn giản hơn) */
export function HeadNumDialog(p: { init: HeadNumSpec | null; onClose: () => void; onApply: (s: HeadNumSpec) => void }) {
  const [spec, setSpec] = useState<HeadNumSpec>(() => extendSpec(structuredClone(p.init ?? HEAD_NUMS[1])));
  const [L, setL] = useState(1);
  const lv = spec.lv[L - 1];
  const parts = splitLevel(lv.text, L);
  const setLv = (patch: Partial<HeadLevel>) => setSpec((s) => ({ ...s, id: 'custom', name: 'Tùy chỉnh', lv: s.lv.map((x, i) => (i === L - 1 ? { ...x, ...patch } : x)) }));
  const setParts = (patch: Partial<typeof parts>) => setLv({ text: joinLevel(L, { ...parts, ...patch }) });
  // xem trước: các cấp tới cấp đang sửa (ít nhất 3), lặp lại để thấy số chạy liên tục
  const depth = Math.max(3, L);
  const seq = [...Array.from({ length: depth }, (_, i) => i + 1), depth, ...(depth > 1 ? [depth - 1] : []), 1, 2];
  const labels = headNumbers(seq, spec);
  return (
    <Dialog title="Đánh số đề mục tự động" onClose={p.onClose} width={640}
      footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(spec)}>Áp dụng</button></>}>
      <div className="hn-dlg">
        <div className="hn-left">
          <div className="muted" style={{ fontSize: 12, marginBottom: 4 }}>Mẫu có sẵn</div>
          {HEAD_NUMS.map((h) => <button key={h.id} className={'hn-preset' + (spec.id === h.id ? ' on' : '')} onClick={() => setSpec(extendSpec(structuredClone(h)))}>{h.name}</button>)}
        </div>
        <div className="hn-right">
          <div className="hn-levels"><span className="muted">Cấp đề mục:</span>
            {Array.from({ length: MAX_HEAD }, (_, i) => i + 1).map((k) => <button key={k} title={`Heading ${k}`} className={L === k ? 'on' : ''} onClick={() => setL(k)}>{k}</button>)}
          </div>
          <div className="form-grid">
            <label>Chữ trước số<input value={parts.before} placeholder="vd: Chương , Phần , Mục " onChange={(e) => setParts({ before: e.target.value })} /></label>
            <label>Kiểu số<select value={lv.fmt} onChange={(e) => setLv({ fmt: e.target.value })}>{NUM_STYLES.map(([v, t]) => <option key={v} value={v}>{t}</option>)}</select></label>
            <label className="chk" style={{ gridColumn: '1 / -1' }}><input type="checkbox" checked={parts.inherit} disabled={L === 1} onChange={(e) => setParts({ inherit: e.target.checked })} /> Kèm số các cấp trên (vd I.1.1 thay vì 1)</label>
            <label>Dấu nối giữa các cấp<input value={parts.sep} disabled={!parts.inherit} onChange={(e) => setParts({ sep: e.target.value })} /></label>
            <label>Chữ sau số<input value={parts.after} placeholder="vd: .  )  :" onChange={(e) => setParts({ after: e.target.value })} /></label>
            <label>Bắt đầu từ<input type="number" min={1} max={999} value={lv.start} onChange={(e) => setLv({ start: Math.max(1, +e.target.value || 1) })} /></label>
            <label>Mẫu (nâng cao, %1 %2 … %9 = số cấp 1, 2 … 9)<input value={lv.text} onChange={(e) => setLv({ text: e.target.value })} /></label>
            <label>Từ lề đến số (cm)<input type="number" step={0.1} min={0} value={lv.at ?? ''} placeholder="0" onChange={(e) => setLv({ at: e.target.value === '' ? undefined : Math.max(0, parseFloat(e.target.value.replace(',', '.')) || 0) })} /></label>
            <label>Từ số đến chữ (cm)<input type="number" step={0.1} min={0} value={lv.gap ?? ''} placeholder="một khoảng trắng" onChange={(e) => setLv({ gap: e.target.value === '' ? undefined : Math.max(0, parseFloat(e.target.value.replace(',', '.')) || 0) })} /></label>
          </div>
          <div className="hn-preview">
            {seq.map((l, i) => { const x = spec.lv[l - 1]; const set = x.at !== undefined || x.gap !== undefined; return <div key={i} style={{ paddingLeft: set ? (x.at ?? 0) * 20 : (l - 1) * 14, fontWeight: l === 1 ? 700 : l === 2 ? 600 : 400, color: l === L ? 'var(--acc)' : undefined }}><span style={{ display: 'inline-block', minWidth: x.gap !== undefined ? x.gap * 20 : undefined, paddingRight: x.gap !== undefined ? 3 : 0 }}>{labels[i]}{x.gap === undefined ? '\u00a0 ' : ''}</span>Đề mục cấp {l}</div>; })}
          </div>
          <p className="muted" style={{ fontSize: 11.5, margin: '6px 0 0' }}>Số tự sinh và chạy liên tục theo thứ tự đề mục trong toàn tài liệu; cấp dưới tự đếm lại khi sang đề mục cấp trên mới. Mục lục dùng cùng số này; lưu DOCX giữ đánh số tự động.</p>
        </div>
      </div>
    </Dialog>
  );
}
/** Gỡ số gõ tay ở đầu đề mục (vd "2.1. ") để không bị trùng khi bật đánh số tự động. */
export function stripManualNumbers(ed: HTMLElement) {
  let n = 0;
  ed.querySelectorAll(HEAD_QUERY).forEach((h) => {
    const t = h.firstChild;
    if (t && t.nodeType === 3) {
      const m = /^\s*((Chương|Phần|Mục)\s+)?([0-9IVXLC]+[.)]?)(\d+[.)]?)*\s+/i.exec(t.textContent ?? '');
      if (m) { t.textContent = (t.textContent ?? '').slice(m[0].length); n++; }
    }
  });
  if (n) notify(`Đã bỏ số gõ tay ở ${n} đề mục để dùng số tự động.`);
}

/* ======== Mục lục: mẫu do người dùng tự chỉnh, lưu ngay trên mục lục (không phụ thuộc kiểu của tài liệu) ======== */
export type TocLevel = { size: number; bold: boolean; italic: boolean; upper: boolean; indent: number; before: number; font?: string; color?: string };
/** ps: mục lục đọc từ tệp Word – định dạng mỗi cấp theo kiểu đoạn TOC n của tệp (data-ps), không dùng lv (lv chỉ để hộp Tùy chỉnh hiện gần đúng) */
export type TocCfg = { title: string; titleAlign: 'left' | 'center'; levels: number; nums: boolean; pages: boolean; rightPages: boolean; leader: 'dots' | 'dash' | 'line' | 'none'; font: string; lv: TocLevel[]; ps?: string[];
  /** mục lục theo kiểu (trường TOC \\t của Word): kiểu → cấp; outline = có lấy cả đề mục (\\o) */
  tsty?: { id: string; l: number }[]; outline?: boolean;
  /** dòng người dùng bỏ khỏi mục lục (Sửa mục lục): khóa "cấp|chữ đề mục" – giữ qua mỗi lần mục lục tự cập nhật */
  skip?: string[];
  /** danh mục hình, bảng: nhãn chú thích gom vào (Hình, Bảng…) */
  tof?: string;
  /** sửa tay trong mục lục (nội dung bên dưới giữ nguyên), khóa như skip: t = chữ (n: vẫn giữ số tự động phía trước), l = cấp, p = số trang */
  ov?: Record<string, TocOv>;
  /** dòng tự thêm: đứng sau dòng có khóa đầu tiên còn trong mục lục ('' = trên cùng) */
  add?: TocAdd[] };
export type TocOv = { t?: string; n?: 1; l?: number; p?: string };
export type TocAdd = { id: string; after: string[]; l: number; t: string; p: string };
/** Khóa một dòng mục lục để ghi nhớ dòng đã bỏ: cấp + chữ đề mục (bỏ khoảng trắng thừa) */
export const tocKey = (l: number, text: string) => `${l}|${text.replace(/\s+/g, ' ').trim()}`;
/** Định dạng mục lục của cấp l (cấp 4–9 suy từ cấp 3: thụt thêm 0,6 cm mỗi cấp) */
export const tocLevel = (cfg: TocCfg, l: number): TocLevel => cfg.lv[l - 1] ?? { ...cfg.lv[cfg.lv.length - 1], indent: Math.round((cfg.lv[cfg.lv.length - 1].indent + 0.6 * (l - cfg.lv.length)) * 100) / 100, before: 0 };
const L = (size: number, bold: boolean, italic: boolean, upper: boolean, indent: number, before: number): TocLevel => ({ size, bold, italic, upper, indent, before });
export const TOC_PRESETS: { name: string; cfg: TocCfg }[] = [
  { name: 'Hành chính', cfg: { title: 'MỤC LỤC', titleAlign: 'center', levels: 3, nums: true, pages: true, rightPages: true, leader: 'dots', font: '', lv: [L(13, true, false, false, 0, 6), L(13, false, false, false, 0.6, 2), L(13, false, true, false, 1.2, 0)] } },
  { name: 'Luận văn', cfg: { title: 'MỤC LỤC', titleAlign: 'center', levels: 3, nums: true, pages: true, rightPages: true, leader: 'dots', font: '', lv: [L(13, true, false, true, 0, 8), L(13, true, false, false, 0.5, 3), L(13, false, false, false, 1, 0)] } },
  { name: 'Hiện đại', cfg: { title: 'Nội dung', titleAlign: 'left', levels: 2, nums: true, pages: true, rightPages: true, leader: 'none', font: 'Arial', lv: [L(12, true, false, false, 0, 8), L(11, false, false, false, 0.6, 2), L(11, false, false, false, 1.2, 0)] } },
  { name: 'Gạch liền', cfg: { title: 'MỤC LỤC', titleAlign: 'center', levels: 2, nums: true, pages: true, rightPages: true, leader: 'line', font: '', lv: [L(13, true, false, false, 0, 6), L(13, false, false, false, 0.8, 2), L(13, false, true, false, 1.6, 0)] } },
  { name: 'Không số trang', cfg: { title: 'MỤC LỤC', titleAlign: 'center', levels: 3, nums: true, pages: false, rightPages: false, leader: 'none', font: '', lv: [L(13, true, false, false, 0, 4), L(13, false, false, false, 0.6, 1), L(13, false, true, false, 1.2, 0)] } },
];
export const DEFAULT_TOC = TOC_PRESETS[0].cfg;
const escH = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;');
/** Dựng HTML mục lục từ cấu hình và danh sách đề mục; mọi định dạng nằm ngay trong mục lục. */
/** dấu dẫn tới số trang: một dấu tab như Word (layoutTabs tính bề rộng tới lề phải); số trang ngay sau chữ thì chỉ cách một khoảng */
const tocLeader = (cfg: TocCfg) => (cfg.rightPages ? `<span class="tabst toc-d ${cfg.leader}" contenteditable="false">&nbsp;</span>` : `<span class="toc-d ${cfg.leader}"></span>`);
export type TocRow = { l: number; num: string; text: string; page: string; /** thứ tự đề mục; dòng tự thêm thì không có */ i?: number };
export type TocOut = TocRow & { k: string; off?: boolean; man?: boolean; /** số trang gõ tay */ mp?: boolean };
/** Các dòng mục lục thật sự hiện: dòng tự động theo đề mục, rồi chồng phần sửa tay (bỏ, đổi chữ, cấp, số trang, dòng thêm). edit: giữ cả dòng đã bỏ */
export function tocRows(cfg: TocCfg, rows: TocRow[], edit = false): TocOut[] {
  const skip = new Set(cfg.skip ?? []), seen = new Map<string, number>(), out: TocOut[] = [];
  for (const r of rows) {
    if (r.l > cfg.levels) continue;
    // hai đề mục trùng cấp, trùng chữ: từ dòng thứ hai thêm số thứ tự để sửa riêng từng dòng
    const b = tocKey(r.l, r.text), n = (seen.get(b) ?? 0) + 1; seen.set(b, n);
    const k = n > 1 ? `${b}\u00b6${n}` : b, o = cfg.ov?.[k];
    out.push({ ...r, k, ...(o ? { man: true, l: o.l ?? r.l, page: o.p ?? r.page, ...(o.p !== undefined ? { mp: true } : {}), ...(o.t !== undefined ? { text: o.t, num: o.n ? r.num : '' } : {}) } : {}), ...(skip.has(k) ? { off: true } : {}) });
  }
  const back = new Map<string, number>(); // nhiều dòng thêm sau cùng một dòng: giữ thứ tự đã thêm
  for (const a of cfg.add ?? []) {
    const at = a.after.find((k) => k === '' || out.some((x) => x.k === k)), i = at === undefined ? out.length - 1 : at === '' ? -1 : out.findIndex((x) => x.k === at);
    const row = { l: a.l, num: '', text: a.t, page: a.p, k: a.id, man: true, mp: true }, n = back.get(at ?? '\u0000') ?? 0; back.set(at ?? '\u0000', n + 1);
    out.splice(i + 1 + n, 0, row);
  }
  return edit ? out : out.filter((r) => !r.off);
}
/** Đổi số trang của một dòng mục lục, giữ định dạng của số cũ (nghiêng, đậm, cỡ chữ) */
export const setTocPage = (p: HTMLElement, text: string) => {
  const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let last: Text | null = null;
  for (let n = tw.nextNode() as Text | null; n; n = tw.nextNode() as Text | null) if (n.data) { if (last) last.data = ''; last = n; }
  if (last) last.data = text; else if (p.lastElementChild) { let e: Element = p.lastElementChild; while (e.lastElementChild) e = e.lastElementChild; e.textContent = text; } else p.textContent = text;
};
/** Đổi kiểu nét nối tới số trang của một dòng; data-ld báo cho lúc lưu sửa điểm dừng tab của dòng đọc từ tệp Word */
export const setRowLeader = (r: HTMLElement, v: TocCfg['leader']) => {
  const d = r.querySelector('.toc-d'); if (!d) return; d.classList.remove('dots', 'dash', 'line', 'none'); d.classList.add(v); if (!r.classList.contains('ps')) return; r.dataset.ld = v;
  try { const l = JSON.parse(r.dataset.tabs ?? '[]') as TabStop[], x = l.filter((t) => t.align === 'right').pop(); if (x) { x.leader = v; r.dataset.tabs = JSON.stringify(l); } } catch { /* không có */ }
};
/** Dòng mục lục theo mẫu các dòng đọc từ tệp Word (tpl): mục còn nguyên chữ → chính dòng gốc (data-ox), chỉ thay số trang; mục mới/đổi
    chữ → chép dòng gốc cùng cấp (kiểu đoạn, tab, định dạng chữ), thay chữ và số trang (data-oxt = dòng mẫu để ghi DOCX) */
export function tocRowFrom(tpl: HTMLElement[], used: Set<HTMLElement>, r: TocRow, nums: boolean): HTMLElement | null {
  const key = (x: string) => x.replace(/[\s\u00a0]+/g, ''), num = nums ? r.num : '';
  const same = tpl.find((e) => e.dataset.ox && !used.has(e) && e.dataset.l === String(r.l) && key(e.querySelector('.toc-t')?.textContent ?? '') === key(num + r.text));
  const src = same ?? tpl.find((e) => e.dataset.l === String(r.l) && !!e.querySelector('.toc-t .tabst') === !!num) ?? tpl.find((e) => e.dataset.l === String(r.l));
  if (!src) return null;
  if (same) used.add(same);
  const el = src.cloneNode(true) as HTMLElement; el.className = 'toc-row ps';
  if (!same) {
    el.dataset.oxt = el.dataset.ox ?? el.dataset.oxt ?? ''; delete el.dataset.ox; delete el.dataset.bm;
    const t = el.querySelector('.toc-t')!; const sep = num ? t.querySelector('.tabst') : null;
    const w = document.createTreeWalker(t, NodeFilter.SHOW_TEXT); let first: Text | null = null;
    for (let n = w.nextNode() as Text | null; n; n = w.nextNode() as Text | null) if (!n.parentElement?.closest('.tabst') && (n.textContent ?? '').trim()) { first = n; break; }
    const box = first ? first.parentElement! : t;
    // chữ mới nằm trong khung định dạng của chữ đầu dòng mẫu; các khung còn lại bỏ
    const shell = box === t ? null : (box.cloneNode(false) as HTMLElement);
    const wrap = (x: string) => { if (!shell) return document.createTextNode(x); const c = shell.cloneNode(false); c.textContent = x; return c; };
    const parts: Node[] = sep ? [wrap(num), sep.cloneNode(true), wrap(r.text)] : [wrap(num ? `${num} ${r.text}` : r.text)];
    t.replaceChildren(...parts);
  }
  const p = el.querySelector<HTMLElement>('.toc-p'); if (p && p.textContent !== r.page) setTocPage(p, r.page);
  if (r.i === undefined) delete el.dataset.hi; else el.dataset.hi = String(r.i);
  return el;
}
export function tocHtml(cfg: TocCfg, rows: TocRow[], edit = false, tpl: HTMLElement[] = []) {
  const head = cfg.title ? `<div class="toc-h" style="text-align:${cfg.titleAlign}">${escH(cfg.title)}</div>` : '';
  // Sửa mục lục: dòng đã bỏ vẫn hiện (mờ, gạch ngang) để khôi phục được; thoát chế độ sửa thì ẩn hẳn
  const bar = edit ? `<div class="toc-bar"><span>Bấm vào dòng để bỏ hoặc khôi phục (Shift+bấm: cả loạt dòng liền nhau)</span><button type="button" data-act="all">Khôi phục tất cả</button><button type="button" data-act="done">Xong</button></div>` : '';
  const used = new Set<HTMLElement>(); tpl = tpl.filter((e) => e.querySelector('.toc-p'));
  const body = tocRows(cfg, rows, edit).map((r) => {
    const k = r.k, hi = r.i === undefined ? '' : ` data-hi="${r.i}"`;
    const ex = edit ? `${r.off ? ' off' : ''}" data-k="${escH(k).replace(/"/g, '&quot;')}` : '';
    const v = tocLevel(cfg, r.l);
    const ps = cfg.ps?.length ? cfg.ps[Math.min(r.l, cfg.ps.length) - 1] : undefined;
    const fr = ps !== undefined && cfg.pages && tpl.length ? tocRowFrom(tpl, used, r, cfg.nums) : null;
    if (fr) { if (edit) { fr.dataset.k = k; if (r.off) fr.classList.add('off'); } else delete fr.dataset.k; return fr.outerHTML; }
    if (ps !== undefined) {
      const page = cfg.pages ? `${tocLeader(cfg)}<span class="toc-p">${r.page}</span>` : '';
      return `<div class="toc-row ps${cfg.rightPages ? '' : ' inline'}${ex}"${hi} data-l="${r.l}"${ps ? ` data-ps="${escH(ps).replace(/"/g, '&quot;')}"` : ''}><span class="toc-t">${cfg.nums && r.num ? r.num + ' ' : ''}${escH(r.text)}</span>${page}</div>`;
    }
    const st = `${v.font ? `font-family:'${v.font}';` : ''}${v.color ? `color:${v.color};` : ''}font-size:${v.size}pt;font-weight:${v.bold ? 700 : 400};font-style:${v.italic ? 'italic' : 'normal'};${v.upper ? 'text-transform:uppercase;' : ''}padding-left:${v.indent}cm;margin-top:${v.before}pt`;
    const page = cfg.pages ? `${tocLeader(cfg)}<span class="toc-p">${r.page}</span>` : '';
    return `<div class="toc-row${cfg.rightPages ? '' : ' inline'}${ex}"${hi} data-l="${r.l}" style="${st}"><span class="toc-t">${cfg.nums && r.num ? r.num + ' ' : ''}${escH(r.text)}</span>${page}</div>`;
  }).join('');
  return `<div class="toc-in"${cfg.font ? ` style="font-family:'${cfg.font}'"` : ''}>${bar}${head}${body || `<div class="muted">${cfg.tof ? `Chưa có chú thích ${escH(cfg.tof)} nào. Thêm bằng Tham chiếu › Chèn chú thích.` : 'Chưa có đề mục. Đặt cấp Đề mục 1/2/3 cho các dòng tiêu đề (Ctrl+Alt+1/2/3).'}</div>`}</div>`;
}
export function readTocCfg(el: HTMLElement): TocCfg {
  const tof = el.dataset.tof;
  try { const c = JSON.parse(el.dataset.cfg ?? ''); if (c && c.lv) return tof ? { ...c, tof } : c; } catch { /* dùng mặc định */ }
  if (tof) return { ...DEFAULT_TOC, title: `DANH MỤC ${tof.toLocaleUpperCase('vi')}`, levels: 1, lv: [L(13, false, false, false, 0, 3)], tof };
  const n = Math.max(1, Math.min(MAX_HEAD, +(el.dataset.toc ?? 3) || 3));
  return { ...DEFAULT_TOC, levels: n };
}
const SAMPLE_ROWS = [
  { l: 1, num: '1.', text: 'Mục tiêu', page: '2', i: 0 }, { l: 2, num: '1.1.', text: 'Phạm vi', page: '2', i: 1 }, { l: 3, num: '1.1.1.', text: 'Đối tượng áp dụng', page: '3', i: 2 },
  { l: 1, num: '2.', text: 'Giải pháp', page: '4', i: 3 }, { l: 2, num: '2.1.', text: 'Soạn thảo', page: '5', i: 4 },
];
/** dòng mẫu cho ô Xem trước: đủ mọi cấp đang hiện (cấp 4 trở đi nối tiếp nhánh 1.1.1.) */
const sampleRows = (n: number) => {
  const deep = Array.from({ length: Math.max(0, n - 3) }, (_, k) => ({ l: k + 4, num: '1.1.1.' + Array.from({ length: k + 1 }, () => '1.').join(''), text: `Đề mục cấp ${k + 4}`, page: '3', i: 0 }));
  const rows = [...SAMPLE_ROWS.slice(0, 3), ...deep, ...SAMPLE_ROWS.slice(3)];
  return rows.map((r, i) => ({ ...r, i }));
};
export function TocDialog(p: { init: TocCfg; fonts: string[]; docLevels?: number; onClose: () => void; onApply: (c: TocCfg) => void }) {
  // số cấp chọn được: từ 1 tới cấp đề mục sâu nhất đang có trong tài liệu (chưa có đề mục: tới cấp 3)
  const maxLv = Math.min(MAX_HEAD, p.docLevels || 3);
  // mục lục đã chọn n cấp → bảng định dạng mở ra có sẵn đủ n dòng để sửa (không phải bấm lại Hiện đến cấp)
  const [c, setC] = useState<TocCfg>(() => { const o: TocCfg = JSON.parse(JSON.stringify(p.init)); return { ...o, lv: Array.from({ length: Math.max(o.lv.length, o.levels) }, (_, i) => tocLevel(o, i + 1)) }; });
  const u = (patch: Partial<TocCfg>) => setC((o) => ({ ...o, ...patch }));
  const ul = (i: number, patch: Partial<TocLevel>) => setC((o) => { const lv = [...o.lv]; lv[i] = { ...tocLevel(o, i + 1), ...patch }; return { ...o, lv }; });
  // hiện đến cấp n → bảng định dạng có đủ n dòng
  const setLevels = (n: number) => setC((o) => ({ ...o, levels: n, lv: Array.from({ length: Math.max(o.lv.length, n) }, (_, i) => tocLevel(o, i + 1)) }));
  return (
    <Dialog title="Tùy chỉnh mục lục" onClose={p.onClose} width={860} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(c)}>Áp dụng</button></>}>
      <div className="toc-dlg">
        <div>
          <div className="bd-lab">Mẫu nhanh</div>
          <div className="toc-presets">{TOC_PRESETS.map((t) => <button key={t.name} className="btn" onClick={() => setC(JSON.parse(JSON.stringify(t.cfg)))}>{t.name}</button>)}</div>
          <div className="form-grid">
            <label className="field">Tiêu đề<input value={c.title} onChange={(e) => u({ title: e.target.value })} /></label>
            <label className="field">Căn tiêu đề<VisualSelect value={c.titleAlign} onChange={(v) => u({ titleAlign: v })} options={[{ value: 'center' as TocCfg['titleAlign'], label: 'Giữa', icon: <AlignCenter size={16} /> }, { value: 'left' as TocCfg['titleAlign'], label: 'Trái', icon: <AlignLeft size={16} /> }]} /></label>
            <div className="field">Hiện đến cấp
              <div className="hn-levels toc-lv" role="radiogroup" aria-label="Hiện đến cấp">
                {Array.from({ length: Math.max(maxLv, c.levels) }, (_, i) => i + 1).map((n) => (
                  <button type="button" key={n} className={(c.levels === n ? 'on' : '') + (n > maxLv ? ' over' : '')} title={n > maxLv ? `Tài liệu mới có đề mục tới cấp ${maxLv}` : `Hiện đề mục cấp 1–${n}`} onClick={() => setLevels(n)}>{n}</button>
                ))}
              </div>
              <span className="muted small">{p.docLevels ? `Tài liệu có đề mục tới cấp ${p.docLevels}.` : 'Tài liệu chưa có đề mục.'}</span>
            </div>
            <label className="field">Phông chung<select value={c.font} onChange={(e) => u({ font: e.target.value })}><option value="">Theo tài liệu</option>{p.fonts.map((f) => <option key={f}>{f}</option>)}</select></label>
            <label className="check"><input type="checkbox" checked={c.nums} onChange={(e) => u({ nums: e.target.checked })} /> Hiện số đề mục</label>
            <label className="check"><input type="checkbox" checked={c.pages} onChange={(e) => u({ pages: e.target.checked })} /> Hiện số trang</label>
            <label className="check"><input type="checkbox" checked={c.rightPages} disabled={!c.pages} onChange={(e) => u({ rightPages: e.target.checked })} /> Số trang sát lề phải</label>
            <label className="field">Dẫn tới số trang<VisualSelect value={c.leader} disabled={!c.pages || !c.rightPages} onChange={(v) => u({ leader: v })} options={([['dots', '. . . . .'], ['dash', '- - - - -'], ['line', '______'], ['none', '(không)']] as [TocCfg['leader'], string][]).map(([v, l]) => ({ value: v, label: l, icon: leaderIcon(v) }))} /></label>
          </div>
          <div className="bd-lab">Định dạng từng cấp</div>
          <table className="toc-lv">
            <thead><tr><th>Cấp</th><th>Phông chữ</th><th>Cỡ</th><th>Màu</th><th>Đậm</th><th>Nghiêng</th><th>HOA</th><th>Thụt (cm)</th><th>Cách trên (pt)</th></tr></thead>
            <tbody>{c.lv.map((v, i) => (
              <tr key={i} className={i + 1 > c.levels ? 'off' : ''}>
                <td>{i + 1}</td>
                <td><select value={v.font ?? ''} onChange={(e) => ul(i, { font: e.target.value })}><option value="">Theo mục lục</option>{p.fonts.map((f) => <option key={f}>{f}</option>)}</select></td>
                <td><input type="number" step={0.5} value={v.size} onChange={(e) => ul(i, { size: +e.target.value })} /></td>
                <td><ColorField label="Màu số của cấp" value={v.color || '#000000'} onChange={(c) => ul(i, { color: c })} /></td>
                <td><input type="checkbox" checked={v.bold} onChange={(e) => ul(i, { bold: e.target.checked })} /></td>
                <td><input type="checkbox" checked={v.italic} onChange={(e) => ul(i, { italic: e.target.checked })} /></td>
                <td><input type="checkbox" checked={v.upper} onChange={(e) => ul(i, { upper: e.target.checked })} /></td>
                <td><input type="number" step={0.1} value={v.indent} onChange={(e) => ul(i, { indent: +e.target.value })} /></td>
                <td><input type="number" step={1} value={v.before} onChange={(e) => ul(i, { before: +e.target.value })} /></td>
              </tr>
            ))}</tbody>
          </table>
          <div className="muted small">Định dạng mục lục được lưu ngay trong mục lục, không dùng chung kiểu với nội dung, nên khi tự cập nhật sẽ không bị đổi hay nhảy kiểu.</div>
        </div>
        <div>
          <div className="bd-lab">Xem trước</div>
          <div className="toc-prev toc" dangerouslySetInnerHTML={{ __html: tocHtml(c, sampleRows(c.levels)) }} />
        </div>
      </div>
    </Dialog>
  );
}

/* ======== Dấu đầu dòng tùy chỉnh ========
   ul[data-bu] (+ biến --bu): ký hiệu của riêng danh sách cấp đó; ul.bu-lv (+ data-bu1..3, --bu1..3): ký hiệu theo cấp cho cả danh sách;
   data-buc / --buc: màu dấu. Ghi DOCX thành lvlText của từng cấp (Word hiển thị đúng ký hiệu). */
export const BULLETS = ['•', '◦', '▪', '■', '□', '◆', '❖', '➢', '►', '▸', '✓', '✔', '★', '○', '●', '–', '-', '+', '*', '.', '→', '⇒', '♦', '☐'];
const q = (s: string) => '"' + s.replace(/\\/g, '\\\\').replace(/"/g, '\\"') + '"';
/** Đã đổi dấu, kiểu số của một cấp → khi lưu DOCX tạo lại định nghĩa đánh số của cả danh sách */
export function markListEdit(u: HTMLElement) {
  let top = u; for (let p = top.parentElement?.closest('ul, ol'); p && p.closest('.ed'); p = p.parentElement?.closest('ul, ol')) top = p as HTMLElement;
  top.dataset.buEdit = '1';
}
/** ảnh làm dấu đầu dòng của danh sách (data-bup: mã nhận dạng ảnh, --bup: địa chỉ ảnh); null = bỏ ảnh */
export function setUlPic(u: HTMLElement, src: string | null) {
  if (!src) { delete u.dataset.bup; u.style.removeProperty('--bup'); return; }
  let h = 0; for (let i = 0; i < src.length; i++) h = (h * 31 + src.charCodeAt(i)) | 0;
  u.dataset.bup = (h >>> 0).toString(36); u.style.setProperty('--bup', `url("${src}")`);
}
export const ulPicSrc = (u?: Element | null) => (u?.hasAttribute('data-bup') ? /^url\(["']?(.*?)["']?\)$/.exec((u as HTMLElement).style.getPropertyValue('--bup').trim())?.[1] : undefined);
export function setUlBullet(u: HTMLElement, sym: string, color?: string) {
  u.dataset.bu = sym; u.style.setProperty('--bu', q(sym)); setUlPic(u, null);
  markListEdit(u);
  if (color) { u.dataset.buc = color; u.style.setProperty('--buc', color); }
}
export function setListBullets(u: HTMLElement, lv: string[], color?: string) {
  let top = u; for (let p = top.parentElement?.closest('ul'); p && p.closest('.ed'); p = p.parentElement?.closest('ul')) top = p as HTMLElement;
  top.classList.add('bu-lv'); top.dataset.buEdit = '1';
  lv.slice(0, 3).forEach((s, i) => { top.dataset['bu' + (i + 1)] = s; top.style.setProperty('--bu' + (i + 1), q(s)); });
  // danh sách theo cấp: bỏ ký hiệu riêng của các cấp con để theo bộ cấp
  [top, ...Array.from(top.querySelectorAll<HTMLElement>('ul'))].forEach((x) => { delete x.dataset.bu; x.style.removeProperty('--bu'); });
  if (color) { top.dataset.buc = color; top.style.setProperty('--buc', color); }
}
export function readBullets(u: HTMLElement): { lv: string[]; color: string } {
  let top = u; for (let p = top.parentElement?.closest('ul'); p && p.closest('.ed'); p = p.parentElement?.closest('ul')) top = p as HTMLElement;
  const lv = [1, 2, 3].map((i) => top.dataset['bu' + i] ?? ['•', '◦', '▪'][i - 1]);
  if (u.dataset.bu) lv[0] = u.dataset.bu;
  return { lv, color: u.dataset.buc ?? top.dataset.buc ?? '' };
}
/** Hộp thoại Định nghĩa dấu đầu dòng: ký hiệu bất kỳ (gõ hoặc chọn), theo từng cấp, màu dấu */
export function BulletDialog(p: { init: { lv: string[]; color: string } | null; onClose: () => void; onApply: (o: { scope: 'level' | 'list'; lv: string[]; color?: string }) => void }) {
  const [lv, setLv] = useState<string[]>(p.init?.lv ?? ['•', '◦', '▪']);
  const [color, setColor] = useState(p.init?.color ?? '');
  const [scope, setScope] = useState<'level' | 'list'>('level');
  const [cur, setCur] = useState(0);
  const set = (i: number, v: string) => setLv((x) => x.map((y, k) => (k === i ? v.slice(0, 4) : y)));
  return (
    <Dialog title="Định nghĩa dấu đầu dòng" onClose={p.onClose} width={560}
      footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!lv[0]?.trim()} onClick={() => p.onApply({ scope, lv: lv.map((x) => x || '•'), color: color || undefined })}>Áp dụng</button></>}>
      <div className="seg" style={{ marginBottom: 10 }}>
        <button className={scope === 'level' ? 'on' : ''} onClick={() => { setScope('level'); setCur(0); }}>Cấp đang chọn</button>
        <button className={scope === 'list' ? 'on' : ''} onClick={() => setScope('list')}>Theo cấp cho cả danh sách (1–3)</button>
      </div>
      <div className="bu-dlg">
        <div>
          {(scope === 'level' ? [0] : [0, 1, 2]).map((i) => (
            <label key={i} className={'bu-lvl' + (cur === i ? ' on' : '')} onClick={() => setCur(i)}>
              {scope === 'level' ? 'Ký hiệu' : `Cấp ${i + 1}`}
              <input value={lv[i]} onFocus={() => setCur(i)} onChange={(e) => set(i, e.target.value)} placeholder="gõ ký tự bất kỳ: + - * . » …" />
            </label>
          ))}
          <label className="bu-lvl">Màu dấu<ColorField label="Màu dấu" value={color || '#000000'} onChange={(c) => setColor(c)} /><button className="link-btn" onClick={() => setColor('')}>Theo màu chữ</button></label>
        </div>
        <div>
          <div className="muted" style={{ fontSize: 12, marginBottom: 4 }}>Bấm để chọn cho {scope === 'level' ? 'ký hiệu' : `cấp ${cur + 1}`}</div>
          <div className="bu-grid">{BULLETS.map((b) => <button key={b} className={lv[cur] === b ? 'on' : ''} onClick={() => set(cur, b)}>{b}</button>)}</div>
          <div className="bu-preview" style={{ ['--buc' as string]: color || 'currentColor' }}>
            {(scope === 'level' ? [0, 0, 0] : [0, 1, 2]).map((l, i) => <div key={i} style={{ paddingLeft: 10 + l * 22 }}><b style={{ color: color || undefined }}>{lv[l] || '•'}</b>&nbsp; Mục danh sách cấp {scope === 'level' ? 'đang chọn' : l + 1}</div>)}
          </div>
        </div>
      </div>
    </Dialog>
  );
}

/** Danh sách đánh số bật lại sau đoạn văn thường (data-cont): như Word, số chạy tiếp từ danh sách cùng kiểu phía trên
    (a, b, c… rồi d, e…). Gặp đề mục thì bắt đầu lại – mỗi mục con đánh số riêng như số đề mục. Tính lại mỗi lần chia trang
    nên thêm/bớt mục ở danh sách trên thì danh sách dưới tự đổi số. */
export function renumberLists(root: HTMLElement) {
  if (!root.querySelector('ol[data-cont]')) return;
  const last = new Map<string, HTMLElement>(), any = new Map<string, HTMLElement>();
  root.querySelectorAll<HTMLElement>('ol, ' + HEAD_QUERY).forEach((el) => {
    if (el.tagName !== 'OL') { last.clear(); return; }
    if (el.parentElement?.closest('ol, ul')) return; // danh sách con: số theo mục cha
    const key = (el.dataset.nf ?? '') + '|' + (el.classList.contains('ml-dec') ? 'm' : '');
    if (el.dataset.cont !== undefined) {
      // "all": người dùng bấm Tiếp tục đánh số → nối với danh sách cùng kiểu phía trên dù có đề mục ở giữa
      const prev = el.dataset.cont === 'all' ? any.get(key) : last.get(key);
      let start = 1;
      if (prev) {
        const v = prev.style.getPropertyValue('--start');
        const base = v !== '' ? +v : (parseInt(prev.getAttribute('start') ?? '1', 10) || 1) - 1;
        start = base + prev.querySelectorAll(':scope > li').length + 1;
      }
      if (start === 1) { if (el.style.getPropertyValue('--start')) el.style.removeProperty('--start'); if (el.hasAttribute('start')) el.removeAttribute('start'); }
      else if (el.getAttribute('start') !== String(start)) { el.style.setProperty('--start', String(start - 1)); el.setAttribute('start', String(start)); }
    }
    last.set(key, el); any.set(key, el);
  });
}
const LIST_KEEP = ['class', 'data-nf', 'data-num', 'data-ilvl', 'type'];
/** Tách danh sách đánh số ngay trước mục li: các mục từ li trở đi sang một <ol> mới cùng kiểu số (trả về ol mới). */
export function splitOlAt(li: HTMLElement): HTMLOListElement {
  const ol = li.parentElement as HTMLOListElement;
  if (ol.firstElementChild === li) return ol;
  const nu = document.createElement('ol');
  for (const a of LIST_KEEP) { const v = ol.getAttribute(a); if (v !== null) nu.setAttribute(a, v); }
  let n: ChildNode | null = li;
  while (n) { const nx: ChildNode | null = n.nextSibling; nu.appendChild(n); n = nx; }
  ol.after(nu);
  return nu;
}
/** Đánh số lại từ đầu (Restart at 1) tại mục li: tách danh sách nếu li ở giữa, bỏ nối tiếp. */
export function restartNumbering(li: HTMLElement) {
  const ol = splitOlAt(li);
  delete ol.dataset.cont;
  ol.style.removeProperty('--start'); ol.removeAttribute('start');
}
/** Tiếp tục đánh số (Continue Numbering): số chạy tiếp từ danh sách cùng kiểu phía trên, kể cả khi có đề mục ở giữa. */
export function continueNumberingAt(li: HTMLElement) {
  const ol = li.parentElement as HTMLOListElement;
  ol.dataset.cont = 'all';
  ol.style.removeProperty('--start'); ol.removeAttribute('start');
}
/** Enter trong mục danh sách đánh số: như người dùng muốn, dòng mới là đoạn thường (không tự đánh số);
    chữ sau con trỏ sang đoạn mới, các mục bên dưới vẫn đánh số tiếp. Trả về đoạn mới để đặt con trỏ. */
export function enterOutOfOl(li: HTMLElement, r: Range): HTMLParagraphElement {
  const ol = li.parentElement as HTMLOListElement;
  const tail = document.createRange(); tail.setStart(r.startContainer, r.startOffset); tail.setEnd(li, li.childNodes.length);
  const frag = tail.extractContents();
  const p = document.createElement('p');
  p.appendChild(frag);
  if (!(p.textContent ?? '').length && !p.querySelector('img,svg')) p.innerHTML = '<br>';
  if (!(li.textContent ?? '').length && !li.querySelector('img,svg')) li.innerHTML = '<br>';
  const nx = li.nextElementSibling as HTMLElement | null;
  if (nx) { const rest = splitOlAt(nx); if (rest.dataset.cont === undefined) rest.dataset.cont = ''; rest.style.removeProperty('--start'); rest.removeAttribute('start'); }
  ol.after(p);
  return p;
}
