/* Nhận xét luồng (Excel 365: Threaded Comments) – thẻ nhận xét nổi cạnh ô và ngăn Nhận xét.
   Một nhận xét = bài gốc + các trả lời; có thể Giải quyết / Mở lại. Ghi chú (Note) là thứ khác: ô có ghi chú thì không thêm nhận xét được (như Excel). */
import { raw } from '../../i18n/raw';
import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { Check, CircleCheck, Ellipsis, MessageSquarePlus, Pencil, RotateCcw, SendHorizontal, Trash2, X as XIcon } from 'lucide-react';
import { PopupMenu, type MenuItem } from '../../shell/Menu';
import type { CmtPost, Thread } from './model';

/** thời điểm hiện tại theo giờ máy, dạng dT của Excel (không múi giờ) "YYYY-MM-DDTHH:MM" */
export const nowStamp = () => {
  const d = new Date(), z = (n: number) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${z(d.getMonth() + 1)}-${z(d.getDate())}T${z(d.getHours())}:${z(d.getMinutes())}`;
};
/** "2026-12-17T10:05" → "17/12/2026 10:05" */
export const fmtCmtTime = (t: string) => {
  const m = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d))?/.exec(t);
  return m ? `${m[3]}/${m[2]}/${m[1]}${m[4] ? ` ${m[4]}:${m[5]}` : ''}` : t;
};
const initials = (n: string) => n.split(/\s+/).filter(Boolean).slice(-2).map((w) => w[0]!.toUpperCase()).join('') || '?';
const hue = (n: string) => { let h = 0; for (const ch of n) h = (h * 31 + ch.charCodeAt(0)) % 360; return h; };
const Avatar = ({ name }: { name: string }) => <span className="cmt-av" style={{ background: `hsl(${hue(name)} 45% 42%)` }} aria-hidden>{raw(initials(name))}</span>;

export type ThreadOps = {
  /** tạo nhận xét mới (ô chưa có) */
  onStart: (text: string) => void;
  onReply: (text: string) => void;
  /** sửa bài: id = id bài gốc hoặc trả lời */
  onEdit: (id: string, text: string) => void;
  onDeleteReply: (id: string) => void;
  onDeleteThread: () => void;
  onResolve: (done: boolean) => void;
};

/** Ô soạn: Ctrl+Enter gửi, Esc hủy */
function Composer(p: { placeholder: string; init?: string; autoFocus?: boolean; label: string; sendLabel?: string; onSend: (t: string) => void; onCancel?: () => void; keepOpen?: boolean }) {
  const [t, setT] = useState(p.init ?? '');
  const [on, setOn] = useState(!!p.autoFocus || !!p.init);
  const ref = useRef<HTMLTextAreaElement>(null);
  useEffect(() => { if (p.autoFocus) requestAnimationFrame(() => { const el = ref.current; if (el) { el.focus(); el.selectionStart = el.selectionEnd = el.value.length; } }); }, [p.autoFocus]);
  const send = () => { const v = t.trim(); if (!v) return; p.onSend(v); setT(''); if (!p.keepOpen) setOn(false); };
  return (
    <div className={'cmt-compose' + (on ? ' on' : '')}>
      <textarea ref={ref} autoFocus={p.autoFocus} rows={on ? 3 : 1} value={t} placeholder={p.placeholder} aria-label={p.label} onFocus={() => setOn(true)}
        onChange={(e) => setT(e.target.value)}
        onKeyDown={(e) => {
          e.stopPropagation();
          if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); send(); }
          else if (e.key === 'Escape') { e.preventDefault(); setT(p.init ?? ''); setOn(false); p.onCancel?.(); }
        }} />
      {on && (
        <div className="cmt-actions">
          <button className="icon-btn" title="Hủy (Esc)" aria-label="Hủy" onClick={() => { setT(p.init ?? ''); setOn(false); p.onCancel?.(); }}><XIcon size={15} /></button>
          <button className="icon-btn primary" title={(p.sendLabel ?? 'Gửi') + ' (Ctrl+Enter)'} aria-label={p.sendLabel ?? 'Gửi'} disabled={!t.trim()} onClick={send}>{p.sendLabel ? <Check size={15} /> : <SendHorizontal size={15} />}</button>
        </div>
      )}
    </div>
  );
}

function Post(p: { post: CmtPost; root?: boolean; thread: Thread; ops: ThreadOps; editing: boolean; setEditing: (id: string | null) => void }) {
  const [menu, setMenu] = useState<{ x: number; y: number } | null>(null);
  const items: MenuItem[] = p.root ? [
    { label: 'Sửa nhận xét', icon: <Pencil size={16} strokeWidth={1.4} />, disabled: p.thread.done, onClick: () => p.setEditing(p.post.id) },
    { label: 'Xóa luồng nhận xét', icon: <Trash2 size={16} strokeWidth={1.4} />, onClick: () => p.ops.onDeleteThread() },
    { label: p.thread.done ? 'Mở lại luồng nhận xét' : 'Giải quyết luồng nhận xét', icon: p.thread.done ? <RotateCcw size={16} strokeWidth={1.4} /> : <CircleCheck size={16} strokeWidth={1.4} />, onClick: () => p.ops.onResolve(!p.thread.done) },
  ] : [
    { label: 'Sửa trả lời', icon: <Pencil size={16} strokeWidth={1.4} />, disabled: p.thread.done, onClick: () => p.setEditing(p.post.id) },
    { label: 'Xóa trả lời', icon: <Trash2 size={16} strokeWidth={1.4} />, onClick: () => p.ops.onDeleteReply(p.post.id) },
  ];
  return (
    <div className={'cmt-post' + (p.root ? ' root' : '')} data-id={p.post.id}>
      <div className="cmt-head">
        <Avatar name={p.post.author} />
        <div className="cmt-who"><b>{raw(p.post.author)}</b><span className="muted small">{fmtCmtTime(p.post.time)}</span></div>
        <button className="icon-btn cmt-more" title={p.root ? 'Thao tác khác của luồng' : 'Thao tác khác của trả lời'} aria-label={p.root ? 'Thao tác luồng nhận xét' : 'Thao tác trả lời'}
          onClick={(e) => { const b = e.currentTarget.getBoundingClientRect(); setMenu({ x: b.right - 200, y: b.bottom + 2 }); }}><Ellipsis size={15} /></button>
      </div>
      {p.editing
        ? <Composer placeholder="Sửa nhận xét" label="Sửa nhận xét" init={p.post.text} autoFocus sendLabel="Lưu" onSend={(t) => { p.ops.onEdit(p.post.id, t); p.setEditing(null); }} onCancel={() => p.setEditing(null)} />
        : <div className="cmt-text">{raw(p.post.text)}</div>}
      {menu && <PopupMenu x={menu.x} y={menu.y} minWidth={200} items={items} onClose={() => setMenu(null)} />}
    </div>
  );
}

/** Nội dung một luồng: bài gốc, trả lời, ô trả lời (hoặc ô bắt đầu khi ô chưa có nhận xét) */
export function ThreadView(p: { thread?: Thread; ops: ThreadOps; focusReply?: boolean; onCancelNew?: () => void }) {
  const [editing, setEditing] = useState<string | null>(null);
  const t = p.thread;
  if (!t) return (
    <div className="cmt-thread new">
      <Composer placeholder="Bắt đầu cuộc trò chuyện" label="Nội dung nhận xét" autoFocus onSend={p.ops.onStart} onCancel={p.onCancelNew} />
    </div>
  );
  return (
    <div className={'cmt-thread' + (t.done ? ' done' : '')}>
      {t.done && (
        <div className="cmt-resolved"><CircleCheck size={14} strokeWidth={1.5} /> Đã giải quyết
          <button className="link-btn" onClick={() => p.ops.onResolve(false)}>Mở lại</button></div>
      )}
      <Post post={t} root thread={t} ops={p.ops} editing={editing === t.id} setEditing={setEditing} />
      {t.replies.map((r) => <Post key={r.id} post={r} thread={t} ops={p.ops} editing={editing === r.id} setEditing={setEditing} />)}
      {!t.done && <Composer key={t.id} placeholder="Trả lời…" label="Trả lời nhận xét" autoFocus={p.focusReply} keepOpen onSend={p.ops.onReply} />}
    </div>
  );
}

/** Thẻ nhận xét nổi cạnh ô (như Excel: rê chuột lên ô có góc tím, hoặc Nhận xét mới/Trả lời) */
export function ThreadCard(p: { at: string; anchor: () => DOMRect | null; thread?: Thread; ops: ThreadOps; focusReply?: boolean; pinned: boolean; onClose: () => void; onPin?: () => void; onEnter?: () => void; onLeave?: () => void }) {
  const ref = useRef<HTMLDivElement>(null);
  const anchorRef = useRef(p.anchor); anchorRef.current = p.anchor;
  const closeRef = useRef(p.onClose); closeRef.current = p.onClose;
  const [pos, setPos] = useState<{ x: number; y: number } | null>(null);
  useLayoutEffect(() => {
    let raf = 0;
    const place = () => {
      const b = anchorRef.current(); const el = ref.current;
      if (!b || !el) { setPos(null); return; }
      const w = el.offsetWidth || 280, h = el.offsetHeight || 120;
      let x = b.right + 10, y = b.top - 4;
      if (x + w > window.innerWidth - 8) x = Math.max(8, b.left - w - 10);
      if (y + h > window.innerHeight - 8) y = Math.max(8, window.innerHeight - h - 8);
      setPos((o) => (o && o.x === x && o.y === y ? o : { x, y }));
    };
    const tick = () => { cancelAnimationFrame(raf); raf = requestAnimationFrame(place); };
    window.addEventListener('scroll', tick, true); window.addEventListener('resize', tick);
    const ro = new ResizeObserver(tick); if (ref.current) ro.observe(ref.current);
    return () => { cancelAnimationFrame(raf); window.removeEventListener('scroll', tick, true); window.removeEventListener('resize', tick); ro.disconnect(); };
  }, [p.at]);
  // đặt lại vị trí sau mỗi lần vẽ (ô dời do chèn hàng, đổi thu phóng…)
  useLayoutEffect(() => {
    const b = anchorRef.current(); const el = ref.current;
    if (!b || !el) { if (pos) setPos(null); return; }
    const w = el.offsetWidth || 290, h = el.offsetHeight || 120;
    let x = b.right + 10, y = b.top - 4;
    if (x + w > window.innerWidth - 8) x = Math.max(8, b.left - w - 10);
    if (y + h > window.innerHeight - 8) y = Math.max(8, window.innerHeight - h - 8);
    if (!pos || pos.x !== x || pos.y !== y) setPos({ x, y });
  });
  useEffect(() => {
    if (!p.pinned) return;
    // bấm ra ngoài thẻ (trừ menu nổi của thẻ) thì đóng như Excel
    const down = (e: MouseEvent) => {
      const el = e.target as HTMLElement;
      if (ref.current?.contains(el) || el.closest('.pop-menu')) return;
      closeRef.current();
    };
    const t = setTimeout(() => window.addEventListener('mousedown', down, true), 0);
    return () => { clearTimeout(t); window.removeEventListener('mousedown', down, true); };
  }, [p.pinned]);
  return (
    <div ref={ref} className={'cmt-card sh-cmt' + (p.thread?.done ? ' done' : '')} role="dialog" aria-label={`Nhận xét ô ${p.at}`}
      style={{ left: pos?.x ?? -9999, top: pos?.y ?? -9999, visibility: pos ? 'visible' : 'hidden' }}
      onMouseEnter={p.onEnter} onMouseLeave={p.onLeave} onMouseDown={(e) => { e.stopPropagation(); p.onPin?.(); }} onFocus={() => p.onPin?.()}
      onKeyDown={(e) => { if (e.key === 'Escape') { e.stopPropagation(); p.onClose(); } }}>
      <ThreadView thread={p.thread} ops={p.ops} focusReply={p.focusReply} onCancelNew={p.onClose} />
    </div>
  );
}

/** Ngăn Nhận xét (Xem lại › Hiện nhận xét): mọi luồng của trang tính theo thứ tự ô */
export function CommentsPane(p: { items: { a: string; t: Thread }[]; cur: string; canNew: boolean; opsOf: (a: string) => ThreadOps; onGo: (a: string) => void; onNew: () => void; onClose: () => void; newAt?: string | null; onCancelNew: () => void }) {
  const list = useRef<HTMLDivElement>(null);
  useEffect(() => { list.current?.querySelector('.cmt-item.on')?.scrollIntoView({ block: 'nearest' }); }, [p.cur]);
  return (
    <aside className="pane right cmt-pane sh-cmt" aria-label="Ngăn Nhận xét">
      <div className="pane-h fx-h">Nhận xét <span>
        <button className="btn small" disabled={!p.canNew} title={p.canNew ? 'Nhận xét mới ở ô đang chọn' : 'Ô đang chọn đã có nhận xét hoặc ghi chú'} onClick={p.onNew}><MessageSquarePlus size={14} /> Mới</button>
        <button className="icon-btn" title="Đóng" aria-label="Đóng ngăn Nhận xét" onClick={p.onClose}><XIcon size={14} /></button></span></div>
      <div className="cmt-list" ref={list}>
        {p.newAt && (
          <div className="cmt-item on"><div className="cmt-at">{p.newAt}</div>
            <ThreadView ops={p.opsOf(p.newAt)} onCancelNew={p.onCancelNew} /></div>
        )}
        {p.items.map(({ a, t }) => (
          <div key={a} className={'cmt-item' + (a === p.cur ? ' on' : '') + (t.done ? ' done' : '')} onMouseDown={(e) => { if (!(e.target as HTMLElement).closest('textarea, button')) p.onGo(a); }}>
            <div className="cmt-at">{raw(a)}</div>
            <ThreadView thread={t} ops={p.opsOf(a)} />
          </div>
        ))}
        {!p.items.length && !p.newAt && <div className="muted small" style={{ padding: 8 }}>Trang tính này chưa có nhận xét. Chọn một ô rồi bấm Mới (Ctrl+Alt+M) để bắt đầu cuộc trò chuyện.</div>}
      </div>
    </aside>
  );
}
