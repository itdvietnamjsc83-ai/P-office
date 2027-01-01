/* Ô Tìm, ô Thay bằng có nút ▾ mở danh sách những nội dung đã tìm, đã thay (find-share.ts hist). Dùng chung cho Writer, Sheet, Slide. */
import { useRef, useState, type ReactNode } from 'react';
import { ChevronDown } from 'lucide-react';
import { rawA } from '../i18n/raw';
import { PopupMenu, type MenuItem } from './Menu';
import { findShare, shareFind } from './find-share';

const cut = (t: string) => (t.length > 48 ? t.slice(0, 47) + '…' : t);
export function FindField(p: { kind: 'find' | 'replace'; /** đang ở thẻ Thay thế: chọn một dòng thì lấy cả chữ tìm và chữ thay */ pair?: boolean; onPick: (f: string | undefined, r: string | undefined) => void; children: ReactNode }) {
  const box = useRef<HTMLSpanElement>(null);
  const [menu, setMenu] = useState<null | { x: number; y: number; w: number; items: MenuItem[] }>(null);
  const open = () => {
    const b = box.current!.getBoundingClientRect(), h = findShare.hist;
    const back = () => setTimeout(() => box.current?.querySelector('input')?.focus(), 0);
    const list: MenuItem[] = p.kind === 'replace'
      ? [...new Set(h.map((x) => x.r).filter((r): r is string => !!r))].map((r) => ({ icon: null, label: rawA(cut(r)), onClick: () => { p.onPick(undefined, r); back(); } }))
      : p.pair ? h.map((x) => ({ icon: null, label: rawA(cut(x.f)), ...(x.r !== undefined ? { shortcut: rawA(x.r ? '→ ' + cut(x.r) : '→ (xóa)') } : {}), onClick: () => { p.onPick(x.f, x.r); back(); } }))
      : [...new Set(h.map((x) => x.f))].map((f) => ({ icon: null, label: rawA(cut(f)), onClick: () => { p.onPick(f, undefined); back(); } }));
    setMenu({ x: b.left, y: b.bottom + 2, w: b.width, items: list.length ? [...list, { sep: true }, { label: 'Xóa danh sách đã nhớ', onClick: () => { shareFind({ hist: [] }); back(); } }] : [{ label: p.kind === 'find' ? 'Chưa tìm nội dung nào' : 'Chưa thay nội dung nào', disabled: true }] });
  };
  return (
    <span className="fr-hist" ref={box} onKeyDown={(e) => { if (e.altKey && e.key === 'ArrowDown') { e.preventDefault(); e.stopPropagation(); open(); } }}>
      {p.children}
      <button type="button" className="fr-hist-b" aria-label={p.kind === 'find' ? 'Nội dung đã tìm' : 'Nội dung đã thay'} title={p.kind === 'find' ? 'Nội dung đã tìm (Alt+↓)' : 'Nội dung đã thay (Alt+↓)'} onMouseDown={(e) => e.preventDefault()} onClick={(e) => { e.preventDefault(); open(); }}><ChevronDown size={14} /></button>
      {menu && <PopupMenu items={menu.items} x={menu.x} y={menu.y} onClose={() => setMenu(null)} />}
    </span>
  );
}
