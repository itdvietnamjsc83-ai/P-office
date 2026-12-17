/* L8 (P2): Phương trình trong Writer như Word – khung phương trình (span.eq), ô sửa dạng tuyến tính,
   thư viện Cấu trúc / Ký hiệu cho tab ngữ cảnh "Phương trình", phương trình có sẵn và "Phương trình của tôi". */
import { useEffect, useLayoutEffect, useRef, useState, type MutableRefObject, type ReactNode } from 'react';
import type { LucideIcon } from 'lucide-react';
import type { MenuItem } from '../../shell/Menu';
import { Dialog } from '../../shell/ui';
import { EQ_PH_TEXT, MATH_AC, PH, eqHtml, eqInner, eqSig, mathHtml } from './math';

export { EQ_PH_TEXT, eqHtml, eqInner, eqSig };
export type EqJc = 'centerGroup' | 'center' | 'left' | 'right';

export const renderEq = (el: HTMLElement) => { el.innerHTML = eqInner(el.dataset.lin ?? '', el.classList.contains('disp'), el.dataset.view); };
export const eqSigOf = (el: HTMLElement) => eqSig(el.dataset.lin ?? '', el.classList.contains('disp'), el.dataset.jc ?? '');

/** xem trước công thức trong menu / thư viện */
export function MathPrev({ lin, disp = true }: { lin: string; disp?: boolean }) {
  return <span className="eq-prev" dangerouslySetInnerHTML={{ __html: mathHtml(lin, disp) }} />;
}

/* ---------- biểu tượng Cấu trúc (nét mảnh như Word) ---------- */
const mk = (draw: ReactNode) => ((p: { size?: number; strokeWidth?: number }) => {
  const n = p.size ?? 16;
  return <svg width={n} height={n} viewBox="0 0 24 24" aria-hidden fill="none" stroke="currentColor" strokeWidth={p.strokeWidth ?? 1.4} strokeLinecap="round" strokeLinejoin="round">{draw}</svg>;
}) as unknown as LucideIcon;
const box = (x: number, y: number, w = 6, h = 6) => <rect x={x} y={y} width={w} height={h} strokeDasharray="1.6 1.4" />;
export const EqIcons = {
  frac: mk(<>{box(9, 2.5)}<path d="M5 12h14" />{box(9, 15.5)}</>),
  script: mk(<>{box(3, 9, 9, 9)}{box(14.5, 3.5, 5.5, 5.5)}</>),
  radical: mk(<><path d="M2.5 13l2.5-1.5 3.5 8 4-16h9" />{box(13, 9, 7, 7)}</>),
  integral: mk(<><path d="M10 21c-1.6 0-2-1-2-2.5V5.5C8 4 8.6 3 10.2 3" /><path d="M8 18.5c0 1.5-.4 2.5-2 2.5" /><path d="M10.2 3c1.4 0 2 .8 2 1.8" />{box(14, 9.5, 6.5, 6.5)}</>),
  nary: mk(<><path d="M15 4H5l6 8-6 8h10" />{box(16.5, 9.5, 5, 5)}</>),
  bracket: mk(<><path d="M7 3c-3 3-3 15 0 18M17 3c3 3 3 15 0 18" />{box(9, 9)}</>),
  func: mk(<><path d="M5 19c2 0 2.5-1.5 3-5l1.5-8c.5-2 1.5-3 3-3" /><path d="M6 10h6" />{box(15, 10, 6, 6)}</>),
  accent: mk(<><path d="M9 5l3-2.5L15 5" />{box(8, 9, 8, 10)}</>),
  limit: mk(<><path d="M3 4v9h4M9 7v6M9 4.2v.1M12 7v6M12 8.5c1-2 4-2 4 .5V13" /><path d="M5 18h6l-1.5-1.5M11 18l-1.5 1.5" />{box(16.5, 14.5, 5, 5)}</>),
  operator: mk(<><path d="M4 9h16M4 15h16" /><path d="M10 3.5l2 2 2-2" /></>),
  matrix: mk(<><path d="M5 3H3v18h2M19 3h2v18h-2" />{box(6, 5, 5, 5)}{box(13, 5, 5, 5)}{box(6, 14, 5, 5)}{box(13, 14, 5, 5)}</>),
  linear: mk(<><path d="M3 12h3M8 8l-1 8M11 12h3M16 9l4 6M20 9l-4 6" /></>),
  professional: mk(<>{box(8, 2.5, 8, 6)}<path d="M4 12h16" />{box(8, 15.5, 8, 6)}</>),
  normalText: mk(<><path d="M5 5h14M12 5v14M9 19h6" /></>),
  display: mk(<><path d="M3 4h18M3 20h18" />{box(7, 8, 10, 8)}</>),
  inline: mk(<><path d="M2 12h4M18 12h4" />{box(7.5, 8, 9, 8)}</>),
};

/* ---------- Cấu trúc (Structures) ---------- */
export type EqStruct = { id: string; label: string; icon: LucideIcon; tip: string; items: { label: string; lin: string; group?: string }[] };
const P = PH;
export const EQ_STRUCTS: EqStruct[] = [
  { id: 'frac', label: 'Phân số', icon: EqIcons.frac, tip: 'Chèn phân số (gõ tắt a/b)', items: [
    { group: 'Phân số', label: 'Phân số đứng', lin: `${P}/${P}` },
    { label: 'Không có gạch phân số', lin: `(${P}¦${P})` },
    { group: 'Phân số thường dùng', label: 'Đạo hàm dy/dx', lin: 'dy/dx' },
    { label: 'Đạo hàm riêng ∂y/∂x', lin: '∂y/∂x' },
    { label: 'Một phần hai', lin: '1/2' },
    { label: 'Pi chia hai', lin: 'π/2' },
  ] },
  { id: 'script', label: 'Chỉ số', icon: EqIcons.script, tip: 'Chèn chỉ số trên/dưới (gõ tắt x^2, x_i)', items: [
    { group: 'Chỉ số trên và dưới', label: 'Chỉ số trên', lin: `${P}^${P}` },
    { label: 'Chỉ số dưới', lin: `${P}_${P}` },
    { label: 'Chỉ số dưới – trên', lin: `${P}_${P}^${P}` },
    { group: 'Chỉ số thường dùng', label: 'x bình phương', lin: 'x^2' },
    { label: 'x chỉ số n', lin: 'x_n' },
    { label: 'e mũ âm iωt', lin: 'e^(-iωt)' },
    { label: 'x chỉ số y bình phương', lin: 'x_y^2' },
  ] },
  { id: 'radical', label: 'Căn', icon: EqIcons.radical, tip: 'Chèn căn bậc hai, bậc ba, bậc n (gõ tắt \\sqrt)', items: [
    { group: 'Căn', label: 'Căn bậc hai', lin: `√${P}` },
    { label: 'Căn bậc n', lin: `√(${P}&${P})` },
    { label: 'Căn bậc ba', lin: `∛${P}` },
    { group: 'Căn thường dùng', label: 'Nghiệm phương trình bậc hai', lin: '(-b±√(b^2-4ac))/2a' },
    { label: 'Căn của a² + b²', lin: '√(a^2+b^2)' },
  ] },
  { id: 'integral', label: 'Tích phân', icon: EqIcons.integral, tip: 'Chèn tích phân (gõ tắt \\int)', items: [
    { group: 'Tích phân', label: 'Tích phân', lin: `∫${P}` },
    { label: 'Tích phân có cận', lin: `∫_${P}^${P} ${P}` },
    { label: 'Tích phân kép', lin: `∬${P}` },
    { label: 'Tích phân kép có cận', lin: `∬_${P}^${P} ${P}` },
    { label: 'Tích phân bội ba', lin: `∭${P}` },
    { label: 'Tích phân đường', lin: `∮${P}` },
    { label: 'Tích phân đường có cận', lin: `∮_${P}^${P} ${P}` },
    { group: 'Vi phân', label: 'dx', lin: 'dx' },
    { label: 'dy', lin: 'dy' },
    { label: 'dθ', lin: 'dθ' },
  ] },
  { id: 'nary', label: 'Toán tử lớn', icon: EqIcons.nary, tip: 'Chèn tổng, tích, hợp, giao (gõ tắt \\sum, \\prod)', items: [
    { group: 'Tổng', label: 'Tổng', lin: `∑${P}` },
    { label: 'Tổng có cận', lin: `∑_${P}^${P} ${P}` },
    { label: 'Tổng có cận dưới', lin: `∑_${P} ${P}` },
    { group: 'Tích và đối tích', label: 'Tích', lin: `∏${P}` },
    { label: 'Tích có cận', lin: `∏_${P}^${P} ${P}` },
    { label: 'Đối tích có cận', lin: `∐_${P}^${P} ${P}` },
    { group: 'Hợp và giao', label: 'Hợp', lin: `⋃_${P}^${P} ${P}` },
    { label: 'Giao', lin: `⋂_${P}^${P} ${P}` },
    { group: 'Toán tử lớn thường dùng', label: 'Tổng k từ 0 đến n', lin: '∑_(k=0)^n (n¦k)' },
    { label: 'Tổng i từ 1 đến n', lin: '∑_(i=1)^n x_i' },
  ] },
  { id: 'bracket', label: 'Dấu ngoặc', icon: EqIcons.bracket, tip: 'Chèn cặp ngoặc tự giãn theo nội dung', items: [
    { group: 'Dấu ngoặc', label: 'Ngoặc tròn', lin: `(${P})` },
    { label: 'Ngoặc vuông', lin: `[${P}]` },
    { label: 'Ngoặc nhọn', lin: `{${P}}` },
    { label: 'Ngoặc góc', lin: `⟨${P}⟩` },
    { label: 'Trị tuyệt đối', lin: `|${P}|` },
    { label: 'Chuẩn', lin: `‖${P}‖` },
    { label: 'Phần nguyên dưới', lin: `⌊${P}⌋` },
    { label: 'Phần nguyên trên', lin: `⌈${P}⌉` },
    { group: 'Ngoặc thường dùng', label: 'Tổ hợp n chập k', lin: '(n¦k)' },
    { label: 'Tổ hợp trong ngoặc góc', lin: '⟨n¦k⟩' },
  ] },
  { id: 'func', label: 'Hàm', icon: EqIcons.func, tip: 'Chèn hàm lượng giác và hàm khác', items: [
    { group: 'Hàm lượng giác', label: 'Sin', lin: `sin ${P}` },
    { label: 'Cos', lin: `cos ${P}` },
    { label: 'Tan', lin: `tan ${P}` },
    { label: 'Cot', lin: `cot ${P}` },
    { label: 'Arcsin', lin: `arcsin ${P}` },
    { label: 'Arccos', lin: `arccos ${P}` },
    { label: 'Arctan', lin: `arctan ${P}` },
    { label: 'Sinh', lin: `sinh ${P}` },
    { group: 'Hàm thường dùng', label: 'Sin θ', lin: 'sin θ' },
    { label: 'Cos 2x', lin: 'cos 2x' },
    { label: 'Công thức tan', lin: 'tan θ=(sin θ)/(cos θ)' },
  ] },
  { id: 'accent', label: 'Dấu phụ', icon: EqIcons.accent, tip: 'Thêm dấu mũ, gạch trên, mũi tên vectơ, chấm', items: [
    { group: 'Dấu phụ', label: 'Mũ', lin: `\\hat ${P}` },
    { label: 'Gạch trên', lin: `\\bar ${P}` },
    { label: 'Mũi tên vectơ', lin: `\\vec ${P}` },
    { label: 'Một chấm', lin: `\\dot ${P}` },
    { label: 'Hai chấm', lin: `\\ddot ${P}` },
    { label: 'Dấu ngã', lin: `\\tilde ${P}` },
    { group: 'Dấu phụ thường dùng', label: 'Vectơ AB', lin: '\\vec (AB)' },
    { label: 'x gạch trên', lin: '\\bar x' },
  ] },
  { id: 'limit', label: 'Giới hạn và Lôgarit', icon: EqIcons.limit, tip: 'Chèn giới hạn, lôgarit, max, min', items: [
    { group: 'Hàm', label: 'Lôgarit cơ số', lin: `log_${P} ${P}` },
    { label: 'Lôgarit', lin: `log ${P}` },
    { label: 'Giới hạn', lin: `lim_(${P}) ${P}` },
    { label: 'Lôgarit tự nhiên', lin: `ln ${P}` },
    { label: 'Giá trị lớn nhất', lin: `max_(${P}) ${P}` },
    { label: 'Giá trị nhỏ nhất', lin: `min_(${P}) ${P}` },
    { group: 'Giới hạn thường dùng', label: 'Giới hạn n → ∞', lin: 'lim_(n→∞) (1+1/n)^n' },
    { label: 'Giới hạn x → 0', lin: 'lim_(x→0) (sin x)/x' },
  ] },
  { id: 'operator', label: 'Toán tử', icon: EqIcons.operator, tip: 'Chèn toán tử và dấu quan hệ', items: [
    { group: 'Toán tử cơ bản', label: 'Định nghĩa bằng', lin: '≔' },
    { label: 'Bằng theo định nghĩa', lin: '≜' },
    { label: 'Đồng nhất', lin: '≡' },
    { label: 'Xấp xỉ', lin: '≈' },
    { label: 'Khác', lin: '≠' },
    { label: 'Nhỏ hơn hoặc bằng', lin: '≤' },
    { label: 'Lớn hơn hoặc bằng', lin: '≥' },
    { label: 'Cộng trừ', lin: '±' },
    { label: 'Suy ra', lin: '⇒' },
    { label: 'Tương đương', lin: '⇔' },
    { label: 'Mũi tên phải', lin: '→' },
    { label: 'Tỉ lệ thuận', lin: '∝' },
  ] },
  { id: 'matrix', label: 'Ma trận', icon: EqIcons.matrix, tip: 'Chèn ma trận và định thức', items: [
    { group: 'Ma trận trống', label: 'Ma trận 1×2', lin: `■(${P}&${P})` },
    { label: 'Ma trận 2×1', lin: `■(${P}@${P})` },
    { label: 'Ma trận 1×3', lin: `■(${P}&${P}&${P})` },
    { label: 'Ma trận 3×1', lin: `■(${P}@${P}@${P})` },
    { label: 'Ma trận 2×2', lin: `■(${P}&${P}@${P}&${P})` },
    { label: 'Ma trận 2×3', lin: `■(${P}&${P}&${P}@${P}&${P}&${P})` },
    { label: 'Ma trận 3×3', lin: `■(${P}&${P}&${P}@${P}&${P}&${P}@${P}&${P}&${P})` },
    { group: 'Ma trận có ngoặc', label: 'Ma trận 2×2 ngoặc tròn', lin: `(■(${P}&${P}@${P}&${P}))` },
    { label: 'Ma trận 2×2 ngoặc vuông', lin: `[■(${P}&${P}@${P}&${P})]` },
    { label: 'Định thức 2×2', lin: `|■(${P}&${P}@${P}&${P})|` },
    { label: 'Ma trận đơn vị 2×2', lin: '(■(1&0@0&1))' },
    { label: 'Ma trận đơn vị 3×3', lin: '(■(1&0&0@0&1&0@0&0&1))' },
  ] },
];
/** menu của một nút Cấu trúc: hình xem trước dạng lưới, nhóm có tiêu đề như Word */
export function structMenu(s: EqStruct, ins: (lin: string) => void): MenuItem[] {
  const out: MenuItem[] = [];
  for (const it of s.items) {
    if (it.group) out.push({ header: true, label: it.group });
    out.push({ label: it.label, preview: <MathPrev lin={it.lin} />, onClick: () => ins(it.lin) });
  }
  return out;
}

/* ---------- Ký hiệu (Symbols) ---------- */
export const EQ_SYMBOLS: { name: string; chars: string }[] = [
  { name: 'Toán cơ bản', chars: '±∞=≠∼×÷!∝<≪>≫≤≥∓≅≈≡∀∁∂√∛∜∪∩∅%°℉℃∆∇∃∄∈∋←↑→↓↔∴+−¬∙⋮⋯⋰⋱ℵℶ∎' },
  { name: 'Chữ Hy Lạp', chars: 'αβγδεϵζηθϑικλμνξοπϖρϱσςτυφϕχψωΓΔΘΛΞΠΣΥΦΨΩ' },
  { name: 'Giống chữ cái', chars: 'ℂℇℊℋℌℍℎℏℐℑℒℓℕ℘ℙℚℛℜℝℤ℧Åℬℭℯℰℱℳℴð' },
  { name: 'Toán tử', chars: '⊕⊖⊗⊘⊙∘∗⋅⋆∧∨⊂⊃⊆⊇∉∌⊢⊣⊤⊥⊨≜≝≔≕≐≗≙≚≢≍≺≻≼≽∥∦∣∤' },
  { name: 'Mũi tên', chars: '↕⇐⇒⇑⇓⇔⇕⟵⟶⟷⟸⟹⟺↦↤↩↪↼⇀↽⇁⇌⇋↗↘↙↖' },
  { name: 'Quan hệ phủ định', chars: '≮≯≰≱≁≄≉≇⊄⊅⊈⊉⊀⊁' },
  { name: 'Hình học', chars: '∟∠∡∢⊾⊿⋕∶∷∵□′″‴' },
];
export const symMenu = (ins: (s: string) => void): MenuItem[] =>
  EQ_SYMBOLS.map((g) => ({ label: g.name, sub: Array.from(g.chars).map((ch) => ({ label: ch, compact: true, preview: <span className="eq-sym">{ch}</span>, onClick: () => ins(ch) })), subCols: 10 }));

/* ---------- Phương trình của tôi (Lưu làm phương trình mới) ---------- */
const MY_KEY = 'poffice.eqs';
export type MyEq = { name: string; lin: string; disp: boolean };
export const loadMyEqs = (): MyEq[] => { try { const v = JSON.parse(localStorage.getItem(MY_KEY) ?? '[]'); return Array.isArray(v) ? v : []; } catch { return []; } };
export const saveMyEqs = (v: MyEq[]) => { try { localStorage.setItem(MY_KEY, JSON.stringify(v)); } catch { /* bỏ qua */ } };

/** Lưu làm phương trình mới (như hộp "Tạo khối dựng sẵn mới" của Word, gọn: Tên + xem trước) */
export function EqSaveDialog(p: { lin: string; disp: boolean; onClose: () => void; onSave: (name: string) => void }) {
  const [name, setName] = useState('');
  const ok = () => { if (name.trim()) p.onSave(name.trim()); };
  return (
    <Dialog title="Lưu làm phương trình mới" onClose={p.onClose} width={420} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" disabled={!name.trim()} onClick={ok}>OK</button></>}>
      <label className="row gap">Tên: <input aria-label="Tên phương trình" autoFocus value={name} style={{ flex: 1 }} onChange={(e) => setName(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') ok(); }} /></label>
      <div className="eq-save-prev"><MathPrev lin={p.lin} disp={p.disp} /></div>
      <p className="muted" style={{ fontSize: 12 }}>Phương trình được lưu vào bộ sưu tập Chèn › Phương trình › Phương trình của tôi.</p>
    </Dialog>
  );
}

/* ---------- Ô sửa phương trình dạng tuyến tính ---------- */
export type EqApi = { insert: (text: string) => void; value: () => string; focus: () => void };
const nextPh = (s: string, from: number, back = false) => (back ? s.lastIndexOf(PH, Math.max(0, from - 1)) : s.indexOf(PH, from));

/** ô nhập nổi dưới khung phương trình: gõ dạng tuyến tính (a/b, x^2, \alpha…), phương trình trong tài liệu đổi ngay;
 *  Tab / Shift+Tab chọn ô giữ chỗ ⬚ kế tiếp, Enter hoặc Esc để xong, Backspace khi trống để xóa phương trình. */
export function EqEditor(p: { el: HTMLElement; api: MutableRefObject<EqApi | null>; onInput: (lin: string) => void; onDone: (how: 'enter' | 'esc' | 'delete') => void }) {
  const [v, setV] = useState(p.el.dataset.lin ?? '');
  const inp = useRef<HTMLInputElement>(null);
  const sel = useRef<[number, number]>([v.length, v.length]);
  const [pos, setPos] = useState<{ x: number; y: number } | null>(null);
  const vRef = useRef(v); vRef.current = v;
  useLayoutEffect(() => {
    let raf = 0, last = '';
    const tick = () => {
      if (!p.el.isConnected) return;
      const r = p.el.getBoundingClientRect();
      const x = Math.max(8, Math.min(window.innerWidth - 470, r.left)), y = Math.min(window.innerHeight - 90, r.bottom + 6);
      const k = `${Math.round(x)},${Math.round(y)}`;
      if (k !== last) { last = k; setPos({ x, y }); }
      raf = requestAnimationFrame(tick);
    };
    tick();
    return () => cancelAnimationFrame(raf);
  }, [p.el]);
  /** đặt vùng chọn ngay (đặt luôn giá trị DOM để React vẽ lại không đẩy con trỏ về cuối), rAF dự phòng khi React vẽ lại muộn */
  const setCaret = (a: number, b = a, nv?: string) => {
    sel.current = [a, b];
    const put = () => { const i = inp.current; if (!i) return; if (nv !== undefined && i.value !== nv) i.value = nv; if (document.activeElement !== i) i.focus(); i.setSelectionRange(a, b); };
    put();
    requestAnimationFrame(() => { const i = inp.current; if (i && sel.current[0] === a && sel.current[1] === b && (document.activeElement !== i || i.selectionStart !== a || i.selectionEnd !== b)) put(); });
  };
  useEffect(() => {
    const s = p.el.dataset.lin ?? '';
    setV(s);
    const ph = s.indexOf(PH);
    if (ph >= 0) setCaret(ph, ph + 1); else setCaret(s.length);
  }, [p.el]); // eslint-disable-line react-hooks/exhaustive-deps
  const commit = (nv: string) => { setV(nv); p.onInput(nv); };
  p.api.current = {
    value: () => vRef.current,
    focus: () => inp.current?.focus(),
    insert: (text) => {
      const cur = vRef.current;
      const [a, b] = inp.current && document.activeElement === inp.current ? [inp.current.selectionStart ?? cur.length, inp.current.selectionEnd ?? cur.length] : sel.current;
      const nv = cur.slice(0, a) + text + cur.slice(b);
      commit(nv);
      const ph = text.indexOf(PH);
      if (ph >= 0) setCaret(a + ph, a + ph + 1, nv); else setCaret(a + text.length, a + text.length, nv);
    },
  };
  const remember = () => { const i = inp.current; if (i) sel.current = [i.selectionStart ?? 0, i.selectionEnd ?? 0]; };
  /** Tự sửa toán học như Word: \alpha + dấu cách → α (dấu cách bị nuốt), \alpha + ký tự khác → α + ký tự đó */
  const onChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    let nv = e.target.value; let c = e.target.selectionStart ?? nv.length;
    const m = /\\([A-Za-z]+)([^A-Za-z])$/.exec(nv.slice(0, c));
    if (m && MATH_AC[m[1]]) {
      const keep = m[2] === ' ' ? '' : m[2];
      const rep = MATH_AC[m[1]] + keep;
      nv = nv.slice(0, c - m[0].length) + rep + nv.slice(c); c = c - m[0].length + rep.length;
      commit(nv); setCaret(c, c, nv); return;
    }
    commit(nv); sel.current = [c, c];
  };
  const onKey = (e: React.KeyboardEvent<HTMLInputElement>) => {
    const i = e.currentTarget;
    if (e.key === 'Enter') { e.preventDefault(); p.onDone('enter'); return; }
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); p.onDone('esc'); return; }
    if (e.key === 'Backspace' && !i.value) { e.preventDefault(); p.onDone('delete'); return; }
    if (e.key === 'Tab') {
      e.preventDefault();
      const s = i.value; const a = i.selectionStart ?? 0, b = i.selectionEnd ?? 0;
      const k = e.shiftKey ? nextPh(s, a, true) : nextPh(s, s.slice(a, b) === PH ? b : a);
      if (k >= 0) setCaret(k, k + 1); else setCaret(e.shiftKey ? 0 : s.length);
      return;
    }
    // Alt+= khi đang sửa: xong phương trình (như Word bật/tắt)
    if (e.altKey && e.code === 'Equal') { e.preventDefault(); p.onDone('enter'); }
  };
  if (!pos) return null;
  return (
    <div className="eq-editor" style={{ left: pos.x, top: pos.y }} onMouseDown={(e) => e.stopPropagation()}>
      <input
        ref={inp}
        autoFocus
        className="eq-input"
        value={v}
        spellCheck={false}
        aria-label="Phương trình dạng tuyến tính"
        placeholder={EQ_PH_TEXT}
        onChange={onChange}
        onKeyDown={onKey}
        onSelect={remember}
        onKeyUp={remember}
        onBlur={remember}
      />
      <div className="eq-hint">a/b phân số · x^2 mũ · x_i chỉ số · √x căn · ■(a&amp;b@c&amp;d) ma trận · \alpha ký hiệu · Tab ô ⬚ kế tiếp · Enter xong</div>
    </div>
  );
}
