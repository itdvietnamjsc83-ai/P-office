/* Các sổ Sheet đang mở, ở cửa sổ này và cửa sổ khác (Gộp kiểu, Gộp kịch bản). Cửa sổ khác trả lời qua BroadcastChannel. */
import { useEffect, useRef } from 'react';
import type { NamedStyle, Scenario } from './model';

export type OpenBook = { id: string; name: string; styles: NamedStyle[]; sheets: { name: string; scen: Scenario[] }[] };
type Msg = { t: 'ask'; from: string } | { t: 'books'; to: string; list: OpenBook[] };
const ME = Math.random().toString(36).slice(2);
const OPEN = new Map<string, () => Omit<OpenBook, 'id'>>();
const chan = typeof BroadcastChannel === 'undefined' ? null : new BroadcastChannel('poffice-books');
const mine = () => [...OPEN].map(([id, f]) => ({ id, ...f() }));
chan?.addEventListener('message', (e: MessageEvent<Msg>) => { if (e.data.t === 'ask') chan.postMessage({ t: 'books', to: e.data.from, list: mine() } satisfies Msg); });

let own = '';
/** sổ gọi hộp thoại (không tự liệt kê mình) */
export const setAsking = (id: string) => { own = id; };
export function useOpenBook(get: () => Omit<OpenBook, 'id'>): string {
  const at = useRef(get); at.current = get;
  const id = useRef(''); if (!id.current) id.current = ME + Math.random().toString(36).slice(2);
  useEffect(() => { const k = id.current; OPEN.set(k, () => at.current()); return () => { OPEN.delete(k); }; }, []);
  return id.current;
}
export function askOpenBooks(): Promise<OpenBook[]> {
  const list = mine().filter((b) => b.id !== own);
  if (!chan) return Promise.resolve(list);
  return new Promise((res) => {
    const on = (e: MessageEvent<Msg>) => { if (e.data.t === 'books' && e.data.to === ME) list.push(...e.data.list); };
    chan.addEventListener('message', on); chan.postMessage({ t: 'ask', from: ME } satisfies Msg);
    setTimeout(() => { chan.removeEventListener('message', on); res(list); }, 300);
  });
}
