/* Hộp thoại Kiểu (Excel: Trang đầu › Kiểu ô › Kiểu ô mới… / chuột phải trên kiểu › Sửa…, Nhân bản…; Alt+').
   Như Excel: tên kiểu, nút "Định dạng…" mở hộp thoại Định dạng ô cho riêng kiểu, và "Kiểu bao gồm" – sáu nhóm
   (Số, Căn chỉnh, Phông, Viền, Tô màu, Bảo vệ), mỗi nhóm có dòng mô tả định dạng hiện tại của kiểu. */
import { useState, type ReactNode } from 'react';
import { Dialog } from '../../shell/ui';
import type { NamedStyle, Style, StyleCat } from './model';
import { CAT_KEYS, STYLE_CATS, styleLabel } from './cell-styles';

const NUM_DESC: Record<string, string> = { general: 'Chung', number: '#,##0.00', int: '#,##0', currency: '#,##0 ₫', percent: '0%', date: 'dd/mm/yyyy', text: '@' };
function numDesc(fmt?: string) {
  if (!fmt) return 'Chung';
  if (fmt.startsWith('c:')) return fmt.slice(2);
  const m = /^(number|currency|percent)(\d)$/.exec(fmt);
  if (m) { const d = +m[2] ? '.' + '0'.repeat(+m[2]) : ''; return m[1] === 'percent' ? `0${d}%` : m[1] === 'currency' ? `#,##0${d} ₫` : `#,##0${d}`; }
  return NUM_DESC[fmt] ?? fmt;
}
const H: Record<string, string> = { left: 'Căn trái', center: 'Căn giữa', right: 'Căn phải', ca: 'Căn giữa qua vùng chọn' };
const V: Record<string, string> = { top: 'Căn trên', middle: 'Căn giữa dọc', bottom: 'Căn dưới' };
/** dòng mô tả từng nhóm (như Excel: "Chung, Căn dưới", "Arial 11", "Không viền", "Không tô", "Đã khóa") */
export function catDesc(cat: StyleCat, s: Style, def: { name: string; size: number }): string {
  switch (cat) {
    case 'num': return numDesc(s.fmt);
    case 'align': return [s.align ? H[s.align] : 'Chung', V[s.valign ?? 'bottom'], s.wrap ? 'Xuống dòng' : '', s.shrink ? 'Co vừa ô' : '', s.indent ? `Thụt lề ${s.indent}` : ''].filter(Boolean).join(', ');
    case 'font': return [`${s.font ?? def.name} ${s.size ?? def.size}`, s.b ? 'Đậm' : '', s.i ? 'Nghiêng' : '', s.u ? 'Gạch chân' : '', s.color ? `màu ${s.color.toUpperCase()}` : ''].filter(Boolean).join(', ');
    case 'border': { const sides = [s.bl && 'Trái', s.br && 'Phải', s.bt && 'Trên', s.bb && 'Dưới'].filter(Boolean); return sides.length ? `Viền ${sides.join(', ').toLowerCase()}` : 'Không viền'; }
    case 'fill': return s.grad ? 'Tô chuyển màu' : s.fill ? `Tô màu ${s.fill.toUpperCase()}` : 'Không tô';
    case 'prot': return [s.unlocked ? 'Không khóa' : 'Đã khóa', s.fhide ? 'Ẩn công thức' : ''].filter(Boolean).join(', ');
  }
}

export function CellStyleDialog(p: {
  /** new: Kiểu ô mới… (theo ví dụ ô hiện hành); edit: Sửa… kiểu đã có */
  mode: 'new' | 'edit';
  init: NamedStyle;
  /** kiểm tra tên (trùng, trống…) – null là hợp lệ */
  nameError: (name: string) => string | null;
  def: { name: string; size: number };
  /** mở hộp thoại Định dạng ô cho kiểu (trả về định dạng mới) */
  renderFormat: (value: Style, done: (s: Style | null) => void) => ReactNode;
  onClose: () => void;
  onApply: (ns: NamedStyle) => void;
}) {
  const builtin = p.init.builtin !== undefined;
  const [name, setName] = useState(builtin ? styleLabel(p.init.name) : p.init.name);
  const [inc, setInc] = useState<StyleCat[]>(p.init.inc);
  const [s, setS] = useState<Style>(p.init.s);
  const [fmtOpen, setFmtOpen] = useState(false);
  const [err, setErr] = useState('');
  const ok = () => {
    const nm = builtin ? p.init.name : name.trim();
    if (!builtin) { const e = p.nameError(nm); if (e) { setErr(e); return; } }
    if (!inc.length) { setErr('Kiểu phải bao gồm ít nhất một nhóm định dạng.'); return; }
    const pick: Style = {};
    for (const c of inc) for (const k of CAT_KEYS[c]) if (s[k] !== undefined) (pick as Record<string, unknown>)[k] = s[k];
    p.onApply({ name: nm, ...(builtin ? { builtin: p.init.builtin } : {}), inc: STYLE_CATS.map((x) => x.k).filter((k) => inc.includes(k)), s: pick });
  };
  return (
    <Dialog title="Kiểu" onClose={p.onClose} width={440} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={ok}>OK</button></>}>
      <div className="cs-dlg">
        <label className="field">Tên kiểu<input autoFocus={!builtin} aria-label="Tên kiểu" value={name} readOnly={builtin} onChange={(e) => { setName(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} /></label>
        <div className="cs-dlg-fmt"><button className="btn" onClick={() => setFmtOpen(true)}>Định dạng…</button></div>
        <fieldset>
          <legend>{p.mode === 'new' ? 'Kiểu bao gồm (theo ví dụ)' : 'Kiểu bao gồm'}</legend>
          {STYLE_CATS.map(({ k, label }) => (
            <label key={k} className="check cs-inc">
              <input type="checkbox" checked={inc.includes(k)} onChange={(e) => setInc((a) => (e.target.checked ? [...a, k] : a.filter((x) => x !== k)))} />
              <span className="cs-inc-l">{label}</span>
              <span className={'cs-inc-d' + (inc.includes(k) ? '' : ' off')}>{catDesc(k, s, p.def)}</span>
            </label>
          ))}
        </fieldset>
        {err && <div className="err-text" role="alert">{err}</div>}
      </div>
      {fmtOpen && p.renderFormat(s, (x) => {
        setFmtOpen(false);
        if (!x) return;
        setS(x);
        // như Excel: đổi định dạng của nhóm nào thì nhóm đó được đánh dấu "bao gồm"
        const changed = STYLE_CATS.map((c) => c.k).filter((c) => CAT_KEYS[c].some((k) => x[k] !== s[k]));
        if (changed.length) setInc((a) => Array.from(new Set([...a, ...changed])));
      })}
    </Dialog>
  );
}
