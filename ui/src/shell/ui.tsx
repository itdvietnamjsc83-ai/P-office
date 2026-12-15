import { useEffect, useState, type ReactNode } from 'react';
import { X } from 'lucide-react';

/* ---------- Thông báo nhanh ---------- */
type ToastMsg = { id: number; text: string };
let push: ((t: string) => void) | null = null;

export function notify(text: string) {
  push?.(text);
}
export const soon = (name: string) => () => notify(`“${name}” sẽ có trong bản dựng sau.`);

export function ToastHost() {
  const [items, setItems] = useState<ToastMsg[]>([]);
  useEffect(() => {
    push = (text) => {
      const id = Date.now() + Math.random();
      setItems((s) => [...s, { id, text }]);
      setTimeout(() => setItems((s) => s.filter((x) => x.id !== id)), 2600);
    };
    return () => {
      push = null;
    };
  }, []);
  return (
    <div className="toasts">
      {items.map((t) => (
        <div key={t.id} className="toast">
          {t.text}
        </div>
      ))}
    </div>
  );
}

/* ---------- Hộp thoại ---------- */
export function Dialog(props: {
  title: string;
  onClose: () => void;
  children: ReactNode;
  footer?: ReactNode;
  width?: number;
}) {
  useEffect(() => {
    const k = (e: KeyboardEvent) => e.key === 'Escape' && props.onClose();
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  }, [props]);
  return (
    <div className="dlg-backdrop" onMouseDown={props.onClose}>
      <div className="dlg" style={{ width: props.width ?? 520 }} onMouseDown={(e) => e.stopPropagation()}>
        <div className="dlg-head">
          <span>{props.title}</span>
          <button className="icon-btn" onClick={props.onClose} aria-label="Đóng">
            <X size={16} />
          </button>
        </div>
        <div className="dlg-body">{props.children}</div>
        {props.footer && <div className="dlg-foot">{props.footer}</div>}
      </div>
    </div>
  );
}

/* ---------- Hộp thoại Ký hiệu (dùng chung) ---------- */
const SYMBOL_SETS: Record<string, string> = {
  'Thường dùng': '©®™§¶…–—•°±×÷≤≥≠≈∞√∑π‰µΩΔ₫€$£¥☐☑☒✓✗←→↑↓↔⇒⇔½¼¾²³№†‡',
  'Toán học': '±×÷≤≥≠≈≡∞√∛∑∏∫∂∇∈∉⊂⊃∪∩∧∨¬∀∃∅∝∠⊥∥°′″',
  'Mũi tên': '←→↑↓↔↕↖↗↘↙⇐⇒⇑⇓⇔⇕➔➜➤↩↪⟵⟶',
  'Tiền tệ': '₫$€£¥¢₩₹₽₺₿',
  'Hy Lạp': 'ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩαβγδεζηθικλμνξοπρστυφχψω',
  'Hình và đánh dấu': '■□▪▫▲△▼▽◆◇○●◎★☆♠♣♥♦✓✔✗✘☐☑☒►◄',
  'Chỉ số, phân số': '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻₀₁₂₃₄₅₆₇₈₉½⅓⅔¼¾⅛',
};
const SPECIALS: [string, string, string][] = [
  ['—', 'Gạch ngang dài', 'Ctrl+Alt+Num -'],
  ['–', 'Gạch ngang ngắn', 'Ctrl+Num -'],
  ['‑', 'Gạch nối không ngắt', 'Ctrl+Shift+-'],
  [' ', 'Khoảng trắng không ngắt', 'Ctrl+Shift+Space'],
  [' ', 'Khoảng trắng dài', ''],
  [' ', 'Khoảng trắng ngắn', ''],
  ['©', 'Bản quyền', 'Ctrl+Alt+C'],
  ['®', 'Đã đăng ký', 'Ctrl+Alt+R'],
  ['™', 'Nhãn hiệu', 'Ctrl+Alt+T'],
  ['§', 'Mục', ''],
  ['¶', 'Đoạn', ''],
  ['…', 'Dấu ba chấm', 'Ctrl+Alt+.'],
  ['“', 'Ngoặc kép mở', ''],
  ['”', 'Ngoặc kép đóng', ''],
];

export function SymbolDialog(props: { onInsert: (ch: string) => void; onClose: () => void }) {
  const [tab, setTab] = useState<'sym' | 'spec'>('sym');
  const [set, setSet] = useState('Thường dùng');
  const [cur, setCur] = useState('©');
  const [code, setCode] = useState('');
  const chars = Array.from(SYMBOL_SETS[set]);
  const hex = (c: string) => c.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0');
  const fromCode = (v: string) => {
    setCode(v);
    const n = parseInt(v, 16);
    if (!isNaN(n) && n > 31 && n < 0x10ffff) setCur(String.fromCodePoint(n));
  };
  return (
    <Dialog
      title="Ký hiệu"
      onClose={props.onClose}
      width={560}
      footer={
        <>
          <button className="btn" onClick={props.onClose}>
            Đóng
          </button>
          <button className="btn primary" onClick={() => props.onInsert(cur)}>
            Chèn
          </button>
        </>
      }
    >
      <div className="seg">
        <button className={tab === 'sym' ? 'on' : ''} onClick={() => setTab('sym')}>
          Ký hiệu
        </button>
        <button className={tab === 'spec' ? 'on' : ''} onClick={() => setTab('spec')}>
          Ký tự đặc biệt
        </button>
      </div>
      {tab === 'sym' ? (
        <>
          <label className="field">
            Nhóm ký hiệu
            <select value={set} onChange={(e) => setSet(e.target.value)}>
              {Object.keys(SYMBOL_SETS).map((k) => (
                <option key={k}>{k}</option>
              ))}
            </select>
          </label>
          <div className="sym-grid">
            {chars.map((c, i) => (
              <button
                key={i}
                className={c === cur ? 'on' : ''}
                onClick={() => setCur(c)}
                onDoubleClick={() => props.onInsert(c)}
                title={`U+${hex(c)}`}
              >
                {c}
              </button>
            ))}
          </div>
          <div className="sym-info">
            <span className="sym-big">{cur}</span>
            <label className="field inline">
              Mã ký tự (Unicode hex)
              <input value={code || hex(cur)} onChange={(e) => fromCode(e.target.value)} style={{ width: 90 }} />
            </label>
            <span className="muted">Mẹo: gõ mã rồi nhấn Alt+X trong văn bản.</span>
          </div>
        </>
      ) : (
        <table className="spec-table">
          <tbody>
            {SPECIALS.map(([c, n, k]) => (
              <tr key={n} className={c === cur ? 'on' : ''} onClick={() => setCur(c)} onDoubleClick={() => props.onInsert(c)}>
                <td className="c">{c.trim() ? c : '·'}</td>
                <td>{n}</td>
                <td className="muted">{k}</td>
              </tr>
            ))}
          </tbody>
        </table>
      )}
    </Dialog>
  );
}
