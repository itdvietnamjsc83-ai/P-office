import { t as t18 } from '../i18n/core';
import { SYM_FONTS, symMap } from './dingbats';
import { useEffect, useRef, useState, type ReactNode } from 'react';
import { ChevronDown, X } from 'lucide-react';
import { useMenu } from './Menu';

/* ---------- Thông báo nhanh ---------- */
type ToastMsg = { id: number; text: string };
let push: ((t: string) => void) | null = null;

export function notify(text: string) {
  push?.(text);
}
export const soon = (name: string) => () => notify(`“${t18(name)}” sẽ có trong bản dựng sau.`);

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

/* ---------- Hộp hỏi nhiều lựa chọn (tự vẽ, không dùng hộp thoại hệ điều hành – luôn bấm được, như Word: Lưu / Không lưu / Hủy) ---------- */
type ChoiceBtn = { id: string; label: string; primary?: boolean };
type Choice = { msg: ReactNode; title: string; buttons: ChoiceBtn[]; resolve: (id: string) => void };
let showChoice: ((c: Choice | null) => void) | null = null;
export function askChoice(msg: ReactNode, buttons: ChoiceBtn[], title = 'P.Office'): Promise<string> {
  return new Promise((resolve) => {
    if (!showChoice) { resolve(buttons.find((b) => b.id === 'cancel')?.id ?? buttons[buttons.length - 1].id); return; }
    showChoice({ msg, title, buttons, resolve });
  });
}
export function ChoiceHost() {
  const [c, setC] = useState<Choice | null>(null);
  useEffect(() => { showChoice = setC; return () => { showChoice = null; }; }, []);
  if (!c) return null;
  const done = (id: string) => { setC(null); c.resolve(id); };
  const cancel = c.buttons.find((b) => b.id === 'cancel')?.id ?? c.buttons[c.buttons.length - 1].id;
  return (
    <Dialog title={c.title} onClose={() => done(cancel)} width={480}
      footer={<>{c.buttons.map((b) => <button key={b.id} className={'btn' + (b.primary ? ' primary' : '')} autoFocus={b.primary} onClick={() => done(b.id)}>{b.label}</button>)}</>}>
      <div className="choice-msg">{c.msg}</div>
    </Dialog>
  );
}

/* ---------- Hộp thoại ---------- */
const DLG_STACK: object[] = [];
/** hộp thoại chặn đang mở (trên cùng ở cuối): khi có hộp chặn, trang tài liệu phía sau bị "khóa" như Office */
const MODAL: { tok: object; box: () => HTMLDivElement | null; last: HTMLElement | null }[] = [];
const topModal = () => (MODAL.length && DLG_STACK[DLG_STACK.length - 1] === MODAL[MODAL.length - 1].tok ? MODAL[MODAL.length - 1] : null);
if (typeof window !== 'undefined') {
  // đăng ký lúc nạp mô-đun → chạy TRƯỚC mọi bộ phím của Writer/Sheet/Slide (cùng pha bắt trên window)
  // phím không xuất phát từ trong hộp thoại (tiêu điểm rơi ra body/trang) → không cho tới tài liệu, đưa tiêu điểm về hộp thoại
  const gate = (e: Event) => {
    const m = topModal(); const b = m?.box(); if (!m || !b) return;
    const t = e.target as Node | null;
    if (t && b.contains(t)) return;
    if (e.type === 'keydown' && (e as KeyboardEvent).key === 'Escape') return; // hộp thoại tự đóng bằng Esc
    e.preventDefault(); e.stopImmediatePropagation();
    const back = m.last?.isConnected && b.contains(m.last) ? m.last : b;
    back.focus({ preventScroll: true });
  };
  for (const ty of ['keydown', 'keypress', 'keyup', 'beforeinput', 'paste', 'cut', 'wheel']) window.addEventListener(ty, gate, { capture: true, passive: false });
  // tiêu điểm không được rời hộp thoại chặn sang trang tài liệu (vd. WebKit bấm nút tăng/giảm của ô số không giữ tiêu điểm)
  window.addEventListener('focusin', (e) => {
    const m = topModal(); const b = m?.box(); if (!m || !b) return;
    const t = e.target as HTMLElement;
    if (b.contains(t)) { m.last = t; return; }
    const back = m.last?.isConnected && b.contains(m.last) ? m.last : b;
    setTimeout(() => { const mm = topModal(); if (mm === m && !b.contains(document.activeElement)) back.focus({ preventScroll: true }); }, 0);
  }, true);
}
/** vị trí người dùng đã kéo hộp thoại tới (theo tiêu đề) – mở lại trong phiên làm việc thì hiện đúng chỗ cũ như Word */
const DLG_POS = new Map<string, { x: number; y: number }>();
/** giữ hộp thoại trong cửa sổ: luôn thấy thanh tiêu đề và ít nhất một khúc hộp để kéo về */
function clampDlg(p: { x: number; y: number }, w: number, headH: number) {
  const keep = Math.min(120, w);
  return { x: Math.round(Math.max(keep - w, Math.min(window.innerWidth - keep, p.x))), y: Math.round(Math.max(0, Math.min(window.innerHeight - Math.max(28, headH), p.y))) };
}
/** hộp thoại → chỗ có tiêu điểm trước khi mở nó: mở hộp này từ hộp kia (Đi tới › Đặc biệt…) thì đóng lại vẫn về đúng trang */
const DLG_PREV = new WeakMap<Element, HTMLElement | null>();
export function Dialog(props: {
  title: string;
  onClose: () => void;
  children: ReactNode;
  footer?: ReactNode;
  width?: number;
  /** nền không tối (hộp thoại có xem trước trực tiếp trên trang tính, như Định dạng có điều kiện) */
  clear?: boolean;
  /** hộp thoại không chặn (như Tìm và Thay thế của Excel): vẫn bấm/gõ được trên trang phía sau */
  modeless?: boolean;
}) {
  const box = useRef<HTMLDivElement>(null);
  // mọi hộp thoại kéo được bằng thanh tiêu đề như Word/Excel (trước đây chỉ hộp không chặn)
  const [off, setOff] = useState<{ x: number; y: number } | null>(() => DLG_POS.get(props.title) ?? null);
  const headH = () => (box.current?.querySelector('.dlg-head') as HTMLElement | null)?.offsetHeight ?? 40;
  const drag = (e: React.MouseEvent) => {
    if (e.button !== 0 || (e.target as HTMLElement).closest('button, input, select, textarea, a')) return;
    e.preventDefault();
    const r = box.current!.getBoundingClientRect(), x0 = e.clientX - r.left, y0 = e.clientY - r.top, w = r.width, hh = headH();
    document.body.classList.add('dlg-dragging');
    let last: { x: number; y: number } | null = null;
    const mm = (ev: MouseEvent) => { last = clampDlg({ x: ev.clientX - x0, y: ev.clientY - y0 }, w, hh); setOff(last); };
    const up = () => {
      window.removeEventListener('mousemove', mm); window.removeEventListener('mouseup', up);
      document.body.classList.remove('dlg-dragging');
      if (last) DLG_POS.set(props.title, last);
    };
    window.addEventListener('mousemove', mm); window.addEventListener('mouseup', up);
  };
  // vị trí nhớ từ lần trước hoặc cửa sổ thu nhỏ lại: kéo hộp thoại về trong màn hình
  useEffect(() => {
    const fit = () => setOff((o) => { if (!o || !box.current) return o; const n = clampDlg(o, box.current.offsetWidth, headH()); return n.x === o.x && n.y === o.y ? o : n; });
    fit();
    window.addEventListener('resize', fit);
    return () => window.removeEventListener('resize', fit);
  }, []);
  const me = useRef({});
  // chỗ đang được chọn trước khi mở hộp thoại (lưới ô, trang soạn thảo…): đóng hộp thoại thì trả lại tiêu điểm như Office,
  // để phím tắt (Ctrl+Z, phím mũi tên…) dùng được ngay mà không phải bấm lại vào trang
  const [[prev, before]] = useState(() => { const a = document.activeElement as HTMLElement | null, d = a?.closest?.('.dlg'); return [a, d ? DLG_PREV.get(d) ?? null : null]; });
  // chỗ con trỏ, vùng bôi đen trong trang soạn: gõ vào ô của hộp thoại thì trình duyệt bỏ mất, trả tiêu điểm lại sẽ rơi về đầu tài liệu
  const [spot] = useState(() => { const s = window.getSelection(); return s?.rangeCount && s.anchorNode && s.focusNode && prev?.isContentEditable && prev.contains(s.anchorNode) ? [s.anchorNode, s.anchorOffset, s.focusNode, s.focusOffset] as const : null; });
  useEffect(() => {
    if (box.current) DLG_PREV.set(box.current, before ?? prev);
    const tok = me.current;
    DLG_STACK.push(tok);
    if (!props.modeless) MODAL.push({ tok, box: () => box.current, last: null });
    return () => {
      const i = DLG_STACK.lastIndexOf(tok); if (i >= 0) DLG_STACK.splice(i, 1);
      const j = MODAL.findIndex((x) => x.tok === tok); if (j >= 0) MODAL.splice(j, 1);
      setTimeout(() => {
        const a = document.activeElement; if (a && a !== document.body) return;
        const to = prev?.isConnected ? prev : before?.isConnected ? before : null, s = window.getSelection();
        const lost = !!spot && to === prev && !!s && !to!.contains(s.anchorNode) && to!.contains(spot[0]) && to!.contains(spot[2]);
        to?.focus({ preventScroll: true });
        if (lost) try { s!.setBaseAndExtent(...spot!); } catch { /* chữ ở đó vừa đổi */ }
      }, 0);
    };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  // như Office: hộp thoại chặn nhận tiêu điểm khi mở (ô nhập trong hộp có autoFocus thì giữ) – phím không còn rơi vào chỗ đang
  // sửa phía sau (ô phương trình, ô đang gõ…), Esc đóng được hộp ngay
  useEffect(() => {
    const b = box.current;
    if (!props.modeless && b && !b.contains(document.activeElement)) b.focus({ preventScroll: true });
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    // hộp thoại lồng nhau (vd. Đầu trang tùy chỉnh trong Thiết lập trang): Esc chỉ đóng hộp thoại trên cùng
    // hộp không chặn: Esc chỉ đóng khi tiêu điểm đang ở trong hộp (gõ Esc trên trang tính là việc của trang tính)
    const k = (e: KeyboardEvent) => e.key === 'Escape' && DLG_STACK[DLG_STACK.length - 1] === me.current && (!props.modeless || !!box.current?.contains(document.activeElement)) && props.onClose();
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  }, [props]);
  return (
    <div className={'dlg-backdrop' + (props.clear ? ' clear' : '') + (props.modeless ? ' modeless' : '')} onMouseDown={props.modeless ? undefined : props.onClose}>
      <div className="dlg" ref={box} role="dialog" tabIndex={-1} aria-label={props.title} style={{ width: props.width ?? 520, ...(off ? { position: 'fixed', left: off.x, top: off.y } : null) }} onMouseDown={(e) => {
        e.stopPropagation();
        // WebKit (macOS): bấm nút tăng/giảm của ô số không đưa tiêu điểm vào ô → lần bấm sau và phím mũi tên rơi ra ngoài
        const f = (e.target as HTMLElement).closest?.('input:not([type=checkbox]):not([type=radio]), select, textarea') as HTMLElement | null;
        if (f && document.activeElement !== f && !(f as HTMLInputElement).disabled) setTimeout(() => { if (f.isConnected && document.activeElement !== f) f.focus({ preventScroll: true }); }, 0);
      }}>
        <div className="dlg-head" onMouseDown={drag}>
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
  'Hoa văn trang bìa': '🙞🙟🙜🙝🙚🙛🙘🙙🙖🙗🙔🙕🙒🙓🙐🙑🙠🙡🙢🙣🙤🙥🙦🙧🙨🙩🙪🙫🙬🙭🙮🙯❦❧☙❖✤✥✦✧❈❉❊❋✿❀❁❂❃❇❄❅❆✻✼✽✾🏵🎔⁂⁜※',
  'Ngôi sao': '★☆✪✫✬✭✮✯✰✡✶✷✸✹✺🟀🟁🟂🟃🟄🟅🟆🟇🟈🟉🟊🟋🟌🟍🟎🟏🟐🟑🟒🟓🟔',
  'Mũi tên đậm': '➙➛➜➝➞➟➠➡➢➣➤➥➦➧➨➩➪➫➬➭➮➯➱➲➳➵➸➺➻➼➽➾⬅⬆⬇⬈⬉⬊⬋⬌⬍🡐🡒🡑🡓🡘🡙🢀🢂🢁🢃🢠🢡🢢🢣⮐⮑⮒⮓⮨⮩⮪⮫',
  'Số trong vòng tròn': '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳❶❷❸❹❺❻❼❽❾❿➀➁➂➃➄➅➆➇➈➉➊➋➌➍➎➏➐➑➒➓⓿',
  'Văn phòng, liên hệ': '☎☏✆🕿🖂🖃✉✍✎✏✐✒🖊🖋🖌🖍✂✁📎🖇🗀🗁🗂🗃🗄🗎🗏🗐🗋🗌🗍🗑🖫🖬🖨🖩🖥🖮🖰🖳🕮🗓🗒⌨⌂⌛⌚🔒🔓☞☜☝☟🖎🖐🖒🖓🖘🖙',
  'Chỉ số, phân số': '⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻₀₁₂₃₄₅₆₇₈₉½⅓⅔¼¾⅛',
};
/** nhóm lấy theo mã của phông ký hiệu Office: chèn vào Writer thì giữ đúng phông + mã, mở bằng Word ra đúng hình của phông đó */
const FONT_SETS = SYM_FONTS.map((f) => ({ font: f as string, chars: Array.from(symMap(f)!.entries()) }));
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

export function SymbolDialog(props: { onInsert: (ch: string, sym?: { font: string; code: number }) => void; onClose: () => void }) {
  const [tab, setTab] = useState<'sym' | 'spec'>('sym');
  const [set, setSet] = useState('Thường dùng');
  const [cur, setCur] = useState('©');
  const [code, setCode] = useState('');
  const [fcode, setFcode] = useState(0); // mã trong phông ký hiệu (nhóm theo phông), 0 = ký tự Unicode thường
  const fset = FONT_SETS.find((f) => f.font === set), chars: [string, number][] = fset ? fset.chars.map(([c, ch]) => [ch, c]) : Array.from(SYMBOL_SETS[set]).map((c) => [c, 0]);
  const put = (c: string, k: number) => props.onInsert(c, fset && k ? { font: fset.font, code: k } : undefined);
  const hex = (c: string) => c.codePointAt(0)!.toString(16).toUpperCase().padStart(4, '0');
  const fromCode = (v: string) => {
    setCode(v);
    const n = parseInt(v, 16);
    if (!isNaN(n) && n > 31 && n < 0x10ffff) setFcode(0), setCur(String.fromCodePoint(n));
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
          <button className="btn primary" onClick={() => put(cur, tab === 'sym' ? fcode : 0)}>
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
            <select value={set} onChange={(e) => { setSet(e.target.value); setFcode(0); setCode(''); }}>
              {Object.keys(SYMBOL_SETS).map((k) => (
                <option key={k}>{k}</option>
              ))}
              <optgroup label="Phông ký hiệu">{FONT_SETS.map((f) => <option key={f.font}>{f.font}</option>)}</optgroup>
            </select>
          </label>
          <div className="sym-grid">
            {chars.map(([c, k], i) => (
              <button
                key={i}
                className={c === cur && k === fcode ? 'on' : ''}
                style={k ? { fontFamily: `"${set}"` } : undefined}
                onClick={() => { setCur(c); setFcode(k); setCode(''); }}
                onDoubleClick={() => put(c, k)}
                title={k ? `${set}: ${k}` : `U+${hex(c)}`}
              >
                {c}
              </button>
            ))}
          </div>
          <div className="sym-info">
            <span className="sym-big" style={fcode ? { fontFamily: `"${set}"` } : undefined}>{cur}</span>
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

/** Ô chọn có hình mẫu (thay <select> khi lựa chọn là kiểu dáng: gạch chân, dẫn tab, hướng giấy…).
    Hiện hình + nhãn của giá trị đang chọn; bấm mở menu các lựa chọn kèm hình. */
export function VisualSelect<T extends string | number>(p: {
  value: T; options: { value: T; label: string; icon?: ReactNode }[]; onChange: (v: T) => void;
  width?: number; title?: string; disabled?: boolean; ariaLabel?: string;
}) {
  const m = useMenu();
  const cur = p.options.find((o) => o.value === p.value);
  return (
    <>
      <button type="button" className="vsel" style={{ width: p.width }} title={p.title} aria-label={p.ariaLabel} aria-haspopup="menu" data-value={String(p.value)} disabled={p.disabled}
        onClick={(e) => m.openBelow(e.currentTarget, p.options.map((o) => ({ label: o.label, icon: o.icon ?? null, checked: o.value === p.value, onClick: () => p.onChange(o.value) })))}>
        {cur?.icon && <span className="vsel-ico">{cur.icon}</span>}
        <span className="vsel-lab">{cur?.label ?? ''}</span>
        <ChevronDown size={12} className="vsel-dd" />
      </button>
      {m.node}
    </>
  );
}
