/* =====================================================================
   Tự lưu phục hồi (AutoRecover): định kỳ chụp tài liệu đang sửa (DOCX/XLSX/
   PPTX dạng byte) vào IndexedDB, kèm mã phiên làm việc và nhịp tim của phiên.
   Khi mở lại P.Office, bản chụp của phiên không còn sống (đóng đột ngột, mất
   điện, trình duyệt sập) được liệt kê ở Center › Phục hồi tài liệu.
   Lưu xong (Ctrl+S / Tự lưu) thì xóa bản chụp. Khoảng chụp mặc định 20 giây,
   điều chỉnh được qua localStorage (poffice.rec.every / poffice.rec.stale, ms).
   ===================================================================== */
import { useEffect, useRef } from 'react';

export interface RecoveryEntry { key: string; session: string; docId: number; app: 'writer' | 'sheet' | 'slide'; name: string; time: number; bytes: Uint8Array }

const DB = 'poffice', STORE = 'recovery', HB = 'poffice.alive.';
const cfg = (k: string, d: number) => { try { const v = +(localStorage.getItem('poffice.rec.' + k) ?? ''); return v > 0 ? v : d; } catch { return d; } };
export const SESSION_ID = Math.random().toString(36).slice(2, 10) + Date.now().toString(36);

const openDb = () => new Promise<IDBDatabase | null>((res) => {
  if (typeof indexedDB === 'undefined') return res(null);
  try {
    const rq = indexedDB.open(DB, 1);
    rq.onupgradeneeded = () => { const db = rq.result; if (!db.objectStoreNames.contains(STORE)) db.createObjectStore(STORE, { keyPath: 'key' }); };
    rq.onsuccess = () => res(rq.result); rq.onerror = () => res(null); rq.onblocked = () => res(null);
  } catch { res(null); }
});
const tx = async <T,>(mode: IDBTransactionMode, fn: (st: IDBObjectStore) => IDBRequest<T>): Promise<T | null> => {
  const db = await openDb(); if (!db) return null;
  return new Promise<T | null>((res) => { try { const t = db.transaction(STORE, mode); const rq = fn(t.objectStore(STORE)); rq.onsuccess = () => res(rq.result); rq.onerror = () => res(null); t.oncomplete = () => db.close(); } catch { res(null); } });
};

export const snapshotKey = (docId: number) => `${SESSION_ID}:${docId}`;
export const putSnapshot = (e: Omit<RecoveryEntry, 'key' | 'session' | 'time'>) => tx('readwrite', (st) => st.put({ ...e, key: snapshotKey(e.docId), session: SESSION_ID, time: Date.now() } satisfies RecoveryEntry));
export const removeSnapshot = (docId: number) => tx('readwrite', (st) => st.delete(snapshotKey(docId)));
export const removeEntry = (key: string) => tx('readwrite', (st) => st.delete(key));
export const listAll = async (): Promise<RecoveryEntry[]> => (await tx('readonly', (st) => st.getAll() as IDBRequest<RecoveryEntry[]>)) ?? [];

/* nhịp tim của phiên: phiên khác còn sống thì không coi bản chụp của nó là cần phục hồi */
let hbTimer: ReturnType<typeof setInterval> | null = null;
export function startHeartbeat() {
  const beat = () => { try { localStorage.setItem(HB + SESSION_ID, String(Date.now())); } catch { /* bỏ qua */ } };
  beat();
  if (!hbTimer) hbTimer = setInterval(beat, Math.max(1000, cfg('every', 20000) / 4));
  window.addEventListener('pagehide', () => { try { localStorage.removeItem(HB + SESSION_ID); } catch { /* bỏ qua */ } });
}
const alive = (session: string) => { try { const t = +(localStorage.getItem(HB + session) ?? 0); return Date.now() - t < cfg('stale', 60000); } catch { return false; } };
/** Bản chụp của các phiên đã kết thúc (không còn nhịp tim), mới nhất trước */
export async function listRecoverable(): Promise<RecoveryEntry[]> {
  const all = await listAll();
  return all.filter((e) => e.session !== SESSION_ID && !alive(e.session)).sort((a, b) => b.time - a.time);
}
/** Dọn bản chụp cũ quá 30 ngày */
export async function purgeOld() { const all = await listAll(); const lim = Date.now() - 30 * 86400000; for (const e of all) if (e.time < lim) await removeEntry(e.key); }

/** Hook dùng chung ba ứng dụng: khi tài liệu có thay đổi chưa lưu, chụp định kỳ; hết dirty (đã lưu) → xóa bản chụp. */
export function useRecovery(o: { docId?: number; app: RecoveryEntry['app']; name: string; dirty: boolean; tick: unknown; getBytes: () => Promise<Uint8Array> }) {
  const lastTick = useRef<unknown>(null);
  const busy = useRef(false);
  const latest = useRef(o); latest.current = o;
  useEffect(() => {
    if (o.docId === undefined) return;
    if (!o.dirty) { lastTick.current = null; void removeSnapshot(o.docId); return; }
    const id = setInterval(async () => {
      const cur = latest.current;
      if (busy.current || !cur.dirty || cur.docId === undefined || lastTick.current === cur.tick) return;
      busy.current = true;
      try { const bytes = await cur.getBytes(); await putSnapshot({ docId: cur.docId, app: cur.app, name: cur.name, bytes }); lastTick.current = cur.tick; }
      catch { /* bỏ qua lần này */ }
      finally { busy.current = false; }
    }, cfg('every', 20000));
    return () => clearInterval(id);
  }, [o.docId, o.dirty]); // eslint-disable-line react-hooks/exhaustive-deps
}
