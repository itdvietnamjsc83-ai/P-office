/* Cửa sổ mới của cùng một tệp (W-161, 31/12/2026): nội dung đi qua kênh đồng bộ của từng ứng dụng, còn phần gắn với TỆP đi qua đây:
   nơi lưu, gói gốc (đối tượng giữ nguyên khi lưu), mật khẩu, thuộc tính, đã lưu hay chưa. Nhờ vậy lưu ở cửa sổ nào cũng ra đúng tệp đó, đủ định dạng.
   Đóng một cửa sổ khi cửa sổ kia còn mở thì không hỏi lưu (như Word, Excel); cửa sổ đóng sau cùng mới hỏi. */
import { useEffect, useRef } from 'react';
import type { DocProps } from './docprops';
import { noteDisk, type FileRef } from './files';
import type { FileProt } from './fileprot';

export type TwinFile<K> = { ref: FileRef | null; name: string; keep: K; prot: FileProt; ro: boolean; props: DocProps; dirty: boolean };
type Msg<K> = { t: 'ask'; from: string } | { t: 'file'; to?: string; f: TwinFile<K>; sig: string } | { t: 'saved'; f: TwinFile<K>; sig: string } | { t: 'there'; from: string } | { t: 'here'; to: string };
const ME = Math.random().toString(36).slice(2);
const OPEN = new Map<number, () => Promise<boolean>>(), CLOSING = new Set<number>();
/** Còn cửa sổ khác giữ cùng tài liệu này không. Hai cửa sổ cùng đóng một lúc thì cả hai đều trả lời không, để không cửa sổ nào mất phần chưa lưu */
export const twinHolds = async (id: number) => { const f = OPEN.get(id); if (!f) return false; CLOSING.add(id); return f(); };
/** người dùng hủy đóng */
export const twinStay = (ids: number[]) => ids.forEach((i) => CLOSING.delete(i));

export function useTwin<K>(o: { app: string; docId?: number; id: string | null; file: () => TwinFile<K>; adopt: (f: TwinFile<K>, saved: boolean) => void }) {
  const at = useRef(o); at.current = o;
  const ch = useRef<BroadcastChannel | null>(null), seen = useRef('');
  const sigOf = (f: TwinFile<K>) => JSON.stringify([f.prot, f.ro, f.props]);
  useEffect(() => {
    if (!o.id || o.docId === undefined || typeof BroadcastChannel === 'undefined') return;
    const c = new BroadcastChannel(`poffice-twin-${o.app}-${o.id}`), doc = o.docId; ch.current = c; seen.current = sigOf(at.current.file());
    const waits = new Set<() => void>();
    c.onmessage = (e: MessageEvent<Msg<K>>) => {
      const m = e.data;
      if (m.t === 'ask') { const f = at.current.file(); c.postMessage({ t: 'file', to: m.from, f, sig: sigOf(f) } satisfies Msg<K>); }
      else if (m.t === 'file' && (!m.to || m.to === ME)) { seen.current = m.sig; at.current.adopt(m.f, false); }
      else if (m.t === 'saved') { seen.current = m.sig; if (m.f.ref?.path) void noteDisk(m.f.ref.path); at.current.adopt(m.f, true); }
      else if (m.t === 'there') { if (!CLOSING.has(doc)) c.postMessage({ t: 'here', to: m.from } satisfies Msg<K>); }
      else if (m.t === 'here' && m.to === ME) waits.forEach((f) => f());
    };
    OPEN.set(doc, () => new Promise((res) => {
      const end = (v: boolean) => { waits.delete(yes); clearTimeout(t); res(v); }, yes = () => end(true), t = setTimeout(() => end(false), 500);
      waits.add(yes); c.postMessage({ t: 'there', from: ME } satisfies Msg<K>);
    }));
    return () => { OPEN.delete(doc); CLOSING.delete(doc); c.close(); ch.current = null; };
  }, [o.id, o.docId]); // eslint-disable-line react-hooks/exhaustive-deps
  // mật khẩu, thuộc tính đổi ở cửa sổ này: cửa sổ kia nhận ngay, để đóng cửa sổ này không mất
  const now = o.id ? sigOf(o.file()) : '';
  useEffect(() => { if (!ch.current || !now || seen.current === now) return; seen.current = now; ch.current.postMessage({ t: 'file', f: at.current.file(), sig: now } satisfies Msg<K>); }, [now]);
  return {
    /** cửa sổ mới vừa nhận nội dung: hỏi phần của tệp */
    ask: () => ch.current?.postMessage({ t: 'ask', from: ME } satisfies Msg<K>),
    saved: (f: TwinFile<K>) => { const sig = sigOf(f); seen.current = sig; ch.current?.postMessage({ t: 'saved', f, sig } satisfies Msg<K>); },
  };
}
