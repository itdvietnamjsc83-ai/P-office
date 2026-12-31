/* Chèn › SmartArt: nhóm bố cục bên trái, hình mẫu ở giữa, xem trước và mô tả bên phải, dàn ý bên dưới (Tab thụt vào thành ý con). */
import { useMemo, useState } from 'react';
import { Dialog } from './ui';
import { t } from '../i18n/core';
import { ShapeBody } from '../apps/slide/SlideView';
import type { Look } from '../apps/slide/new-shape';
import type { Shape } from '../apps/slide/model';
import { CATS, SMARTS, parseOutline, smartShape, smartSpec, smartThumb } from '../apps/slide/smart-art';

const THUMB = new Map<string, string>();
const thumb = (i: number) => { const s = SMARTS[i]; let v = THUMB.get(s.id); if (!v) THUMB.set(s.id, (v = smartThumb(s))); return v; };
export function SmartDialog(p: { look: Look; edit?: Shape | null; onClose: () => void; onOk: (sh: Shape) => void }) {
  const was = useMemo(() => (p.edit ? smartSpec(p.edit, p.look) : null), []); // eslint-disable-line react-hooks/exhaustive-deps
  const demo = (s: (typeof SMARTS)[number]) => (s.demo ?? 'Ý thứ nhất\nÝ thứ hai\nÝ thứ ba').split('\n').map((l) => /^\t*/.exec(l)![0] + t(l.trim())).join('\n');
  const [cat, setCat] = useState<string>(''), [sm, setSm] = useState(was?.sm ?? SMARTS[0]), [text, setText] = useState(was?.text ?? demo(SMARTS[0])), [own, setOwn] = useState(!!was), [color, setColor] = useState(was?.color ?? '');
  const list = SMARTS.map((s, i) => [s, i] as const).filter(([s]) => !cat || s.cat === cat), nodes = parseOutline(text);
  const L: Look = { ...p.look, ptPx: 4 / 3 }, sh = useMemo(() => smartShape(sm, nodes, L, color), [sm, text, color]); // eslint-disable-line react-hooks/exhaustive-deps
  const choose = (s: (typeof SMARTS)[number]) => { setSm(s); if (!own) setText(demo(s)); }, ok = () => p.onOk(smartShape(sm, nodes, p.look, color));
  /** Tab, Shift+Tab: đổi cấp các dòng đang chọn */
  const key = (e: React.KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key !== 'Tab' || e.ctrlKey || e.altKey) return; e.preventDefault(); const el = e.currentTarget, a = el.selectionStart, b = el.selectionEnd, s0 = text.lastIndexOf('\n', a - 1) + 1, e0 = text.indexOf('\n', b) < 0 ? text.length : text.indexOf('\n', b);
    const L0 = text.slice(s0, e0).split('\n'), L1 = L0.map((l) => (e.shiftKey ? l.replace(/^(\t| {1,2})/, '') : '\t' + l)), mid = L1.join('\n'); setOwn(true); setText(text.slice(0, s0) + mid + text.slice(e0));
    requestAnimationFrame(() => { el.selectionStart = Math.max(s0, a + L1[0].length - L0[0].length); el.selectionEnd = b + mid.length - (e0 - s0); });
  };
  const lv = (d: number) => { const el = document.querySelector<HTMLTextAreaElement>('.sma-text'); if (!el) return; el.focus(); key({ key: 'Tab', shiftKey: d < 0, ctrlKey: false, altKey: false, preventDefault() {}, currentTarget: el } as unknown as React.KeyboardEvent<HTMLTextAreaElement>); };
  return (
    <Dialog title={was ? 'Sửa sơ đồ SmartArt' : 'Chọn sơ đồ SmartArt'} onClose={p.onClose} width={940} footer={<><button className="btn primary" disabled={!nodes.length} onClick={ok}>Đồng ý</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="sma">
        <div className="sma-cats">{['', ...CATS].map((c) => <button key={c} className={cat === c ? 'on' : ''} onClick={() => { setCat(c); const f = SMARTS.find((s) => !c || s.cat === c); if (f && c && sm.cat !== c) choose(f); }}>{c || 'Tất cả'}</button>)}</div>
        <div className="sma-grid">{list.map(([s, i]) => <button key={s.id} title={s.name} aria-label={s.name} className={s === sm ? 'on' : ''} onClick={() => choose(s)} onDoubleClick={ok} dangerouslySetInnerHTML={{ __html: thumb(i) }} />)}</div>
        <div className="sma-side">
          <div className="sma-prev"><div style={{ width: sh.w, height: sh.h, position: 'relative', transform: 'scale(.5)', transformOrigin: '0 0' }}><ShapeBody sh={sh} /></div></div>
          <b>{sm.name}</b><p>{sm.tip}</p>
          <div className="sma-colors"><span>Màu</span>{['', ...(p.look.accents ?? []).slice(0, 6)].map((c, i) => <button key={i} title={c ? c : 'Nhiều màu'} className={color === c ? 'on' : ''} onClick={() => setColor(c)} style={{ background: c || `linear-gradient(90deg, ${(p.look.accents ?? ['#4472C4', '#ED7D31', '#70AD47']).slice(0, 4).map((q, k, l) => `${q} ${(k / l.length) * 100}% ${((k + 1) / l.length) * 100}%`).join(',')})` }} />)}</div>
        </div>
        <div className="sma-in"><div className="sma-bar"><span>Nội dung: mỗi dòng một ý, thụt vào là ý con</span><button className="btn small" onClick={() => lv(1)}>Thụt vào (Tab)</button><button className="btn small" onClick={() => lv(-1)}>Đưa ra (Shift+Tab)</button></div>
          <textarea className="sma-text" rows={6} value={text} spellCheck={false} onKeyDown={key} onChange={(e) => { setOwn(true); setText(e.target.value); }} /></div>
      </div>
    </Dialog>
  );
}
