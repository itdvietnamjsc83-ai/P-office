import { useState, type CSSProperties } from 'react';
import { Dialog, notify } from '../../shell/ui';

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

const STYLES: [FontSpec['style'], string][] = [['r', 'Thường'], ['i', 'Nghiêng'], ['b', 'Đậm'], ['bi', 'Đậm nghiêng']];
const SIZES = [8, 9, 10, 10.5, 11, 12, 13, 13.5, 14, 16, 18, 20, 24, 28, 36, 48, 72];

export function FontDialog(p: { fonts: string[]; init: FontSpec; onClose: () => void; onApply: (f: FontSpec) => void; onDefault: (f: FontSpec, scope: 'doc' | 'all') => void }) {
  const [f, setF] = useState<FontSpec>(p.init);
  const [tab, setTab] = useState<'f' | 'a'>('f');
  const [fx, setFx] = useState(false);
  const [def, setDef] = useState(false);
  const u = (patch: Partial<FontSpec>) => setF((o) => ({ ...o, ...patch }));
  const ck = (k: keyof FontSpec, label: string, extra?: Partial<FontSpec>) => <label className="check"><input type="checkbox" checked={!!f[k]} onChange={(e) => u({ [k]: e.target.checked, ...(e.target.checked ? extra : {}) } as Partial<FontSpec>)} /> {label}</label>;
  return (
    <Dialog title="Phông chữ" onClose={p.onClose} width={600} footer={<>
      <button className="btn" onClick={() => setDef(true)}>Đặt làm mặc định</button>
      <button className="btn" onClick={() => setFx(true)}>Hiệu ứng văn bản…</button>
      <span style={{ flex: 1 }} />
      <button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(f)}>OK</button></>}>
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
            <label className="field">Màu chữ<input type="color" value={f.color} onChange={(e) => u({ color: e.target.value })} /></label>
            <label className="field">Kiểu gạch chân<select value={f.ul} onChange={(e) => u({ ul: e.target.value as FontSpec['ul'] })}><option value="none">(không)</option><option value="single">Gạch đơn</option><option value="words">Chỉ gạch dưới từ</option><option value="double">Gạch đôi</option><option value="thick">Gạch đậm</option><option value="dotted">Chấm</option><option value="dashed">Nét đứt</option><option value="wavy">Gợn sóng</option></select></label>
            <label className="field">Màu gạch chân<input type="color" value={f.ulColor} disabled={f.ul === 'none'} onChange={(e) => u({ ulColor: e.target.value })} /></label>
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
        <label className="field">Màu viền<input type="color" value={v.outlineColor} onChange={(e) => setV({ ...v, outlineColor: e.target.value })} /></label>
        <label className="check"><input type="checkbox" checked={v.glow} onChange={(e) => setV({ ...v, glow: e.target.checked })} /> Phát sáng</label>
        <label className="field">Màu sáng<input type="color" value={v.glowColor} onChange={(e) => setV({ ...v, glowColor: e.target.value })} /></label>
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
export function readPara(b: HTMLElement | undefined, MM: number): ParaSpec {
  const cs = b ? getComputedStyle(b) : null;
  const ti = cs ? parseFloat(cs.textIndent) : 0;
  const lh = b?.style.lineHeight ?? '';
  return {
    align: cs?.textAlign === 'start' ? 'left' : cs?.textAlign ?? 'left',
    outline: b ? (/^H[1-3]$/.test(b.tagName) ? +b.tagName[1] : +(b.dataset.outline ?? 0)) : 0,
    collapsed: b?.dataset.collapsed === '1',
    left: cs ? +(parseFloat(cs.marginLeft) / MM / 10).toFixed(2) : 0,
    right: cs ? +(parseFloat(cs.marginRight) / MM / 10).toFixed(2) : 0,
    mirror: b?.dataset.mirror === '1',
    special: ti > 0.5 ? 'first' : ti < -0.5 ? 'hanging' : 'none',
    by: ti ? +(Math.abs(ti) / MM / 10).toFixed(2) : 1.27,
    before: cs ? Math.round((parseFloat(cs.marginTop) * 72) / 96) : 0,
    after: cs ? Math.round((parseFloat(cs.marginBottom) * 72) / 96) : 6,
    ls: lh === '1' ? 'single' : lh === '1.5' ? '1.5' : lh === '2' ? 'double' : lh.endsWith('pt') ? 'exact' : 'multiple',
    at: lh && !isNaN(parseFloat(lh)) ? parseFloat(lh) : 1.45,
    noSpaceSame: b?.dataset.ctx === '1',
    widow: b?.dataset.widow !== '0', keep: b?.dataset.keep === '1', keepLines: b?.dataset.keeplines !== '0', pbb: b?.dataset.pbb === '1',
    noLn: b?.dataset.noln === '1', noHyph: b?.dataset.nohyph === '1',
  };
}
export function applyPara(b: HTMLElement, st: ParaSpec) {
  b.style.textAlign = st.align;
  b.style.marginLeft = st.left + 'cm';
  b.style.marginRight = st.right + 'cm';
  b.style.textIndent = st.special === 'first' ? st.by + 'cm' : st.special === 'hanging' ? -st.by + 'cm' : '';
  b.style.paddingLeft = st.special === 'hanging' ? st.by + 'cm' : '';
  b.style.marginTop = st.before + 'pt';
  b.style.marginBottom = st.after + 'pt';
  b.style.lineHeight = st.ls === 'single' ? '1' : st.ls === '1.5' ? '1.5' : st.ls === 'double' ? '2' : st.ls === 'exact' ? st.at + 'pt' : st.ls === 'atleast' ? `max(1.2em, ${st.at}pt)` : String(st.at);
  b.style.hyphens = st.noHyph ? 'manual' : '';
  const ds = b.dataset;
  ds.widow = st.widow ? '1' : '0'; ds.keep = st.keep ? '1' : '0'; ds.keeplines = st.keepLines ? '1' : '0'; ds.pbb = st.pbb ? '1' : '0';
  ds.ctx = st.noSpaceSame ? '1' : ''; ds.mirror = st.mirror ? '1' : ''; ds.noln = st.noLn ? '1' : ''; ds.nohyph = st.noHyph ? '1' : '';
  if (!/^H[1-3]$/.test(b.tagName)) { if (st.outline) ds.outline = String(st.outline); else delete ds.outline; }
  ds.collapsed = st.collapsed && st.outline ? '1' : '';
}
const LS: [ParaSpec['ls'], string][] = [['single', 'Một dòng'], ['1.5', '1,5 dòng'], ['double', 'Hai dòng'], ['atleast', 'Ít nhất'], ['exact', 'Chính xác'], ['multiple', 'Bội số']];

export function ParaDialog(p: { blocks: HTMLElement[]; MM: number; onClose: () => void; onDone: () => void; onDefault: (st: ParaSpec, scope: 'doc' | 'all') => void; onTabs: () => void }) {
  const [st, setSt] = useState<ParaSpec>(() => readPara(p.blocks[0], p.MM));
  const [tab, setTab] = useState<'i' | 'b'>('i');
  const [def, setDef] = useState(false);
  const u = (patch: Partial<ParaSpec>) => setSt((o) => ({ ...o, ...patch }));
  const isHead = !!p.blocks[0] && /^H[1-3]$/.test(p.blocks[0].tagName);
  const ck = (k: keyof ParaSpec, label: string) => <label className="check"><input type="checkbox" checked={!!st[k]} onChange={(e) => u({ [k]: e.target.checked } as Partial<ParaSpec>)} /> {label}</label>;
  const lhPrev = st.ls === 'single' ? 1 : st.ls === '1.5' ? 1.5 : st.ls === 'double' ? 2 : st.ls === 'multiple' ? st.at : Math.max(1, st.at / 11);
  return (
    <Dialog title="Đoạn văn" onClose={p.onClose} width={600} footer={<>
      <button className="btn" onClick={p.onTabs}>Tab…</button>
      <button className="btn" onClick={() => setDef(true)}>Đặt làm mặc định</button>
      <span style={{ flex: 1 }} />
      <button className="btn" onClick={p.onClose}>Hủy</button>
      <button className="btn primary" onClick={() => { p.blocks.forEach((b) => applyPara(b, st)); p.onDone(); }}>OK</button></>}>
      {!p.blocks.length && <div className="group-note">Đặt con trỏ vào đoạn văn trước khi mở hộp thoại.</div>}
      <div className="seg">
        <button className={tab === 'i' ? 'on' : ''} onClick={() => setTab('i')}>Thụt lề và giãn cách</button>
        <button className={tab === 'b' ? 'on' : ''} onClick={() => setTab('b')}>Ngắt dòng và trang</button>
      </div>
      {tab === 'i' ? (
        <>
          <div className="bd-lab">Chung</div>
          <div className="form-grid three">
            <label className="field">Căn lề<select value={st.align} onChange={(e) => u({ align: e.target.value })}><option value="left">Trái</option><option value="center">Giữa</option><option value="right">Phải</option><option value="justify">Đều hai bên</option></select></label>
            <label className="field">Cấp dàn ý<select value={st.outline} disabled={isHead} onChange={(e) => u({ outline: +e.target.value })}><option value={0}>Văn bản thường</option>{Array.from({ length: 9 }, (_, i) => <option key={i} value={i + 1}>Cấp {i + 1}</option>)}</select></label>
            <label className="check" style={{ alignSelf: 'end' }}><input type="checkbox" disabled={!st.outline} checked={st.collapsed} onChange={(e) => u({ collapsed: e.target.checked })} /> Thu gọn khi mở</label>
          </div>
          <div className="bd-lab">Thụt lề</div>
          <div className="form-grid three">
            <label className="field">{st.mirror ? 'Trong' : 'Trái'} (cm)<input type="number" step={0.25} value={st.left} onChange={(e) => u({ left: +e.target.value })} /></label>
            <label className="field">Đặc biệt<select value={st.special} onChange={(e) => u({ special: e.target.value as ParaSpec['special'] })}><option value="none">(không)</option><option value="first">Dòng đầu</option><option value="hanging">Treo</option></select></label>
            <label className="field">Bằng (cm)<input type="number" step={0.01} disabled={st.special === 'none'} value={st.by} onChange={(e) => u({ by: +e.target.value })} /></label>
            <label className="field">{st.mirror ? 'Ngoài' : 'Phải'} (cm)<input type="number" step={0.25} value={st.right} onChange={(e) => u({ right: +e.target.value })} /></label>
            {ck('mirror', 'Thụt lề đối xứng')}
          </div>
          <div className="bd-lab">Giãn cách</div>
          <div className="form-grid three">
            <label className="field">Trước (pt)<input type="number" step={6} min={0} value={st.before} onChange={(e) => u({ before: +e.target.value })} /></label>
            <label className="field">Giãn dòng<select value={st.ls} onChange={(e) => { const ls = e.target.value as ParaSpec['ls']; u({ ls, at: ls === 'exact' || ls === 'atleast' ? 18 : ls === 'multiple' ? 1.15 : st.at }); }}>{LS.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></label>
            <label className="field">Giá trị{st.ls === 'exact' || st.ls === 'atleast' ? ' (pt)' : ''}<input type="number" step={st.ls === 'multiple' ? 0.05 : 1} disabled={['single', '1.5', 'double'].includes(st.ls)} value={st.at} onChange={(e) => u({ at: +e.target.value })} /></label>
            <label className="field">Sau (pt)<input type="number" step={6} min={0} value={st.after} onChange={(e) => u({ after: +e.target.value })} /></label>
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
        <label className="field">Căn<select value={cur.align} onChange={(e) => setCur({ ...cur, align: e.target.value as TabStop['align'] })}><option value="left">Trái</option><option value="center">Giữa</option><option value="right">Phải</option></select></label>
        <label className="field">Dẫn<select value={cur.leader} onChange={(e) => setCur({ ...cur, leader: e.target.value as TabStop['leader'] })}><option value="none">(không)</option><option value="dots">. . . . . .</option><option value="dash">- - - - - -</option><option value="line">______</option></select></label>
      </div>
      <button className="btn" onClick={() => setList([...list.filter((x) => x.pos !== cur.pos), cur].sort((a, b) => a.pos - b.pos))}>Đặt điểm dừng</button>
      <div className="tab-list">{list.map((t) => <div key={t.pos}>{String(t.pos).replace('.', ',')} cm · {t.align === 'left' ? 'Trái' : t.align === 'center' ? 'Giữa' : 'Phải'} · {t.leader === 'none' ? 'không dẫn' : t.leader === 'dots' ? 'dẫn chấm' : t.leader === 'dash' ? 'dẫn gạch' : 'gạch liền'} <button className="link-btn" onClick={() => setList(list.filter((x) => x !== t))}>Xóa</button></div>)}{!list.length && <span className="muted small">Chưa có điểm dừng. Mặc định mỗi 1,27 cm.</span>}</div>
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
.ed ol[data-nf="${f.id}"]>li::before{content:${cssStr(f.before)} counter(pli,${f.style}) ${cssStr(f.after)};position:absolute;right:calc(100% + 6px);white-space:nowrap;text-align:${f.align};min-width:22px;${f.bold ? 'font-weight:700;' : ''}${f.color ? `color:${f.color};` : ''}}`).join('\n');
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
        <label className="field">Màu số<input type="color" value={f.color || '#000000'} onChange={(e) => setF({ ...f, color: e.target.value })} /></label>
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
export const HEAD_NUMS: { id: string; name: string; sample: string[]; css: string }[] = [
  { id: 'dec', name: '1. – 1.1. – 1.1.1.', sample: ['1.', '1.1.', '1.1.1.'], css: 'h1::before{content:counter(hn1) ". "}h2::before{content:counter(hn1) "." counter(hn2) ". "}h3::before{content:counter(hn1) "." counter(hn2) "." counter(hn3) ". "}' },
  { id: 'roman', name: 'I. – 1. – a)', sample: ['I.', '1.', 'a)'], css: 'h1::before{content:counter(hn1,upper-roman) ". "}h2::before{content:counter(hn2) ". "}h3::before{content:counter(hn3,lower-alpha) ") "}' },
  { id: 'chuong', name: 'Chương 1 – 1.1 – 1.1.1', sample: ['Chương 1', '1.1', '1.1.1'], css: 'h1::before{content:"Chương " counter(hn1) ". "}h2::before{content:counter(hn1) "." counter(hn2) " "}h3::before{content:counter(hn1) "." counter(hn2) "." counter(hn3) " "}' },
];
export function headNumCss(id: string | null) {
  const h = HEAD_NUMS.find((x) => x.id === id);
  if (!h) return '';
  const scoped = h.css.replace(/h([123])::before/g, '.hnum .body-ed h$1::before');
  return `.hnum .body-ed{counter-reset:hn1}.hnum .body-ed h1{counter-increment:hn1;counter-reset:hn2}.hnum .body-ed h2{counter-increment:hn2;counter-reset:hn3}.hnum .body-ed h3{counter-increment:hn3}${scoped}`;
}
/** Số đề mục để in vào mục lục (khớp với mẫu đang bật). */
export function headNumbers(levels: number[], id: string | null): string[] {
  const c = [0, 0, 0];
  const roman = (n: number) => ['', 'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'][n] ?? String(n);
  return levels.map((l) => {
    c[l - 1]++; for (let i = l; i < 3; i++) c[i] = 0;
    if (!id) return '';
    if (id === 'roman') return l === 1 ? roman(c[0]) + '.' : l === 2 ? c[1] + '.' : 'abcdefghij'[c[2] - 1] + ')';
    if (id === 'chuong') return l === 1 ? `Chương ${c[0]}.` : l === 2 ? `${c[0]}.${c[1]}` : `${c[0]}.${c[1]}.${c[2]}`;
    return c.slice(0, l).join('.') + '.';
  });
}
/** Gỡ số gõ tay ở đầu đề mục (vd "2.1. ") để không bị trùng khi bật đánh số tự động. */
export function stripManualNumbers(ed: HTMLElement) {
  let n = 0;
  ed.querySelectorAll('h1,h2,h3').forEach((h) => {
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
export type TocCfg = { title: string; titleAlign: 'left' | 'center'; levels: 1 | 2 | 3; nums: boolean; pages: boolean; rightPages: boolean; leader: 'dots' | 'dash' | 'line' | 'none'; font: string; lv: [TocLevel, TocLevel, TocLevel] };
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
export function tocHtml(cfg: TocCfg, rows: { l: number; num: string; text: string; page: string; i: number }[]) {
  const head = cfg.title ? `<div class="toc-h" style="text-align:${cfg.titleAlign}">${escH(cfg.title)}</div>` : '';
  const body = rows.filter((r) => r.l <= cfg.levels).map((r) => {
    const v = cfg.lv[r.l - 1];
    const st = `${v.font ? `font-family:'${v.font}';` : ''}${v.color ? `color:${v.color};` : ''}font-size:${v.size}pt;font-weight:${v.bold ? 700 : 400};font-style:${v.italic ? 'italic' : 'normal'};${v.upper ? 'text-transform:uppercase;' : ''}padding-left:${v.indent}cm;margin-top:${v.before}pt`;
    const page = cfg.pages ? `<span class="toc-d ${cfg.leader}"></span><span class="toc-p">${r.page}</span>` : '';
    return `<div class="toc-row${cfg.rightPages ? '' : ' inline'}" data-hi="${r.i}" data-l="${r.l}" style="${st}"><span class="toc-t">${cfg.nums && r.num ? r.num + ' ' : ''}${escH(r.text)}</span>${page}</div>`;
  }).join('');
  return `<div class="toc-in"${cfg.font ? ` style="font-family:'${cfg.font}'"` : ''}>${head}${body || '<div class="muted">Chưa có đề mục. Đặt cấp Đề mục 1/2/3 cho các dòng tiêu đề (Ctrl+Alt+1/2/3).</div>'}</div>`;
}
export function readTocCfg(el: HTMLElement): TocCfg {
  try { const c = JSON.parse(el.dataset.cfg ?? ''); if (c && c.lv) return c; } catch { /* dùng mặc định */ }
  const n = +(el.dataset.toc ?? 3) as 1 | 2 | 3;
  return { ...DEFAULT_TOC, levels: n };
}
const SAMPLE_ROWS = [
  { l: 1, num: '1.', text: 'Mục tiêu', page: '2', i: 0 }, { l: 2, num: '1.1.', text: 'Phạm vi', page: '2', i: 1 }, { l: 3, num: '1.1.1.', text: 'Đối tượng áp dụng', page: '3', i: 2 },
  { l: 1, num: '2.', text: 'Giải pháp', page: '4', i: 3 }, { l: 2, num: '2.1.', text: 'Soạn thảo', page: '5', i: 4 },
];
export function TocDialog(p: { init: TocCfg; fonts: string[]; onClose: () => void; onApply: (c: TocCfg) => void }) {
  const [c, setC] = useState<TocCfg>(JSON.parse(JSON.stringify(p.init)));
  const u = (patch: Partial<TocCfg>) => setC((o) => ({ ...o, ...patch }));
  const ul = (i: number, patch: Partial<TocLevel>) => setC((o) => { const lv = [...o.lv] as TocCfg['lv']; lv[i] = { ...lv[i], ...patch }; return { ...o, lv }; });
  return (
    <Dialog title="Tùy chỉnh mục lục" onClose={p.onClose} width={860} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(c)}>Áp dụng</button></>}>
      <div className="toc-dlg">
        <div>
          <div className="bd-lab">Mẫu nhanh</div>
          <div className="toc-presets">{TOC_PRESETS.map((t) => <button key={t.name} className="btn" onClick={() => setC(JSON.parse(JSON.stringify(t.cfg)))}>{t.name}</button>)}</div>
          <div className="form-grid">
            <label className="field">Tiêu đề<input value={c.title} onChange={(e) => u({ title: e.target.value })} /></label>
            <label className="field">Căn tiêu đề<select value={c.titleAlign} onChange={(e) => u({ titleAlign: e.target.value as TocCfg['titleAlign'] })}><option value="center">Giữa</option><option value="left">Trái</option></select></label>
            <label className="field">Hiện đến cấp<select value={c.levels} onChange={(e) => u({ levels: +e.target.value as TocCfg['levels'] })}><option value={1}>1</option><option value={2}>2</option><option value={3}>3</option></select></label>
            <label className="field">Phông chung<select value={c.font} onChange={(e) => u({ font: e.target.value })}><option value="">Theo tài liệu</option>{p.fonts.map((f) => <option key={f}>{f}</option>)}</select></label>
            <label className="check"><input type="checkbox" checked={c.nums} onChange={(e) => u({ nums: e.target.checked })} /> Hiện số đề mục</label>
            <label className="check"><input type="checkbox" checked={c.pages} onChange={(e) => u({ pages: e.target.checked })} /> Hiện số trang</label>
            <label className="check"><input type="checkbox" checked={c.rightPages} disabled={!c.pages} onChange={(e) => u({ rightPages: e.target.checked })} /> Số trang sát lề phải</label>
            <label className="field">Dẫn tới số trang<select value={c.leader} disabled={!c.pages || !c.rightPages} onChange={(e) => u({ leader: e.target.value as TocCfg['leader'] })}><option value="dots">. . . . .</option><option value="dash">- - - - -</option><option value="line">______</option><option value="none">(không)</option></select></label>
          </div>
          <div className="bd-lab">Định dạng từng cấp</div>
          <table className="toc-lv">
            <thead><tr><th>Cấp</th><th>Phông chữ</th><th>Cỡ</th><th>Màu</th><th>Đậm</th><th>Nghiêng</th><th>HOA</th><th>Thụt (cm)</th><th>Cách trên (pt)</th></tr></thead>
            <tbody>{c.lv.map((v, i) => (
              <tr key={i} className={i + 1 > c.levels ? 'off' : ''}>
                <td>{i + 1}</td>
                <td><select value={v.font ?? ''} onChange={(e) => ul(i, { font: e.target.value })}><option value="">Theo mục lục</option>{p.fonts.map((f) => <option key={f}>{f}</option>)}</select></td>
                <td><input type="number" step={0.5} value={v.size} onChange={(e) => ul(i, { size: +e.target.value })} /></td>
                <td><input type="color" value={v.color || '#000000'} onChange={(e) => ul(i, { color: e.target.value })} /></td>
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
          <div className="toc-prev toc" dangerouslySetInnerHTML={{ __html: tocHtml(c, SAMPLE_ROWS) }} />
        </div>
      </div>
    </Dialog>
  );
}
