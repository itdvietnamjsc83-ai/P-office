/* Trình chiếu hai màn hình: cửa sổ người thuyết trình (màn hình máy tính) điều khiển cửa sổ khán giả
   (màn hình thứ hai/máy chiếu). Hai cửa sổ trao đổi qua sự kiện của vỏ (bản cài đặt) hoặc BroadcastChannel (bản web).
   Cửa sổ khán giả mở theo địa chỉ #__show:<mã>, chỉ hiển thị trang chiếu toàn màn hình. */
import { tauri } from '../../shell/desktop';
import type { ShowSetup, SlideT, Stroke } from './model';
import type { Deck } from './SlideView';

export type ShowState = { pos: number; extra: number; played: number; mStep: number; screen: '' | 'black' | 'white'; ended: boolean; ink: Record<string, Stroke[]>; laser: [number, number] | null };
export type ShowKey = { key: string; ctrlKey?: boolean; altKey?: boolean; metaKey?: boolean };
export type ShowMsg =
  | { t: 'hello' }
  | { t: 'deck'; slides: SlideT[]; deck: Deck; setup: ShowSetup; start: number; order?: number[] }
  | { t: 'state'; st: ShowState }
  | { t: 'key'; k: ShowKey }
  | { t: 'click' }
  /** khán giả bấm vào liên kết trên trang chiếu: cửa sổ người thuyết trình chuyển trang */
  | { t: 'link'; to: string }
  /** video, âm thanh phát hoặc dừng ở cửa sổ người thuyết trình: cửa sổ khán giả làm theo */
  | { t: 'media'; id: string; play: boolean; at: number }
  | { t: 'end' };
export type ShowLink = { send: (m: ShowMsg) => void; on: (h: (m: ShowMsg) => void) => () => void; close: () => void };

type TEvent = { emit: (n: string, p: unknown) => Promise<void>; listen: (n: string, h: (e: { payload: unknown }) => void) => Promise<() => void> };

/** Kênh giữa hai cửa sổ của một lần trình chiếu. */
export function showLink(id: string): ShowLink {
  const ev = (tauri() as unknown as { event?: TEvent } | null)?.event;
  const name = 'po-show-' + id;
  if (ev) {
    const offs: Promise<() => void>[] = [];
    return {
      send: (m) => { void ev.emit(name, m).catch(() => undefined); },
      on: (h) => { const p = ev.listen(name, (e) => h(e.payload as ShowMsg)); offs.push(p); return () => { void p.then((f) => f()); }; },
      close: () => { offs.forEach((p) => void p.then((f) => f())); },
    };
  }
  const bc = new BroadcastChannel(name);
  const hs = new Set<(m: ShowMsg) => void>();
  let closed = false;
  bc.onmessage = (e) => hs.forEach((h) => h(e.data as ShowMsg));
  return {
    send: (m) => { if (!closed) bc.postMessage(m); },
    on: (h) => { hs.add(h); return () => { hs.delete(h); }; },
    close: () => { closed = true; bc.close(); },
  };
}

/** Mở cửa sổ khán giả trên màn hình thứ hai. Trả về false khi máy chỉ có một màn hình (trình chiếu như cũ trong một cửa sổ).
    Bản web: chỉ khi bật thử (localStorage poffice.showDual=1) thì mở cửa sổ bật lên. */
export async function openAudience(id: string): Promise<boolean> {
  const t = tauri();
  if (t) {
    try { return await t.core.invoke<boolean>('open_audience', { id }); } catch { return false; }
  }
  if (localStorage.getItem('poffice.showDual') !== '1') return false;
  return !!window.open(`${location.pathname}${location.search}#__show:${id}`, 'po-show-' + id, 'popup=yes,width=960,height=560');
}
export function closeAudience(id: string) {
  const t = tauri();
  if (t) void t.core.invoke('close_audience', { id }).catch(() => undefined);
}
/** Cắm/rút màn hình khi đang chiếu: còn một màn hình thì đóng cửa sổ khán giả, có màn hình thứ hai thì mở lại.
    Trả về trạng thái hiện tại; null khi không phải bản cài đặt hoặc vỏ chưa có lệnh này. */
export async function syncAudience(id: string): Promise<boolean | null> {
  const t = tauri(); if (!t) return null;
  try { return await t.core.invoke<boolean>('sync_audience', { id }); } catch { return null; }
}
