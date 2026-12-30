/* Chia đôi tài liệu (Xem › Chia đôi, làm lại 31/12/2026): hai vùng xem của CÙNG một tài liệu trong cùng một cửa sổ, cách nhau bằng thanh ngang kéo được.
   Vùng dưới là một Writer thứ hai nhận nội dung qua kênh đồng bộ, không có khung riêng: Ribbon, thanh trạng thái, thu phóng, Hoàn tác là của
   khung chung và theo vùng vừa chạm (như Word). Trước đây vùng dưới là iframe có thanh trạng thái, chế độ Tập trung riêng. */
import { flushSync } from 'react-dom';
import { useRef, useSyncExternalStore, type ReactNode, useEffect, useLayoutEffect } from 'react';
import { Shell, type ShellProps } from '../../shell/Shell';

/** phần của khung chung theo vùng đang dùng */
export type PaneChrome = Pick<ShellProps, 'tabs' | 'statusLeft' | 'statusRight' | 'zoom' | 'setZoom' | 'onUndo' | 'onRedo' | 'canUndo' | 'canRedo' | 'requestTab' | 'leftPane' | 'rightPane'> & Partial<Pick<ShellProps, 'tabAction' | 'onComments' | 'printPreview' | 'printSettings' | 'onPrint'>>;
/** cửa nối vùng dưới với tài liệu chính */
export class SplitHost {
  /** vùng dưới đang được dùng */
  low = false; chrome: PaneChrome | null = null; private n = 0; private subs = new Set<() => void>();
  /** own: khung chung lấy trọn phần của vùng đang dùng (Slide: ngăn trang chiếu, xem trước khi in của riêng vùng đó) */
  own = false;
  /** Slide: hai vùng chung một nội dung và một dãy bước Hoàn tác, mỗi vùng giữ trang đang xem của mình */
  hist?: unknown; doc: Record<string, unknown> | null = null; readonly step: { top?: (d: number) => void; low?: (d: number) => void } = {};
  private takers = new Set<(d: never) => void>();
  onDoc(f: (d: never) => void) { this.takers.add(f); return () => { this.takers.delete(f); }; }
  shareDoc(d: object, from: (d: never) => void) { const v = d as Record<string, unknown>; if (this.doc && Object.keys(v).every((k) => v[k] === this.doc![k])) return; this.doc = v; this.takers.forEach((f) => { if (f !== from) f(d as never); }); }
  constructor(readonly id: string, readonly act: () => SplitActs, readonly zoom0: number, readonly top0: number) {}
  sub = (f: () => void) => { this.subs.add(f); return () => { this.subs.delete(f); }; };
  rev = () => this.n;
  private bump() { this.n++; this.subs.forEach((f) => f()); }
  /** cuộn đồng bộ hai vùng (mặc định cuộn riêng để tham chiếu chỗ khác) */
  sync = false;
  /** vùng thứ hai tự thu trang cho vừa bề ngang khi chuyển sang chia dọc */
  fitLow?: () => void;
  toggleSync() { this.sync = !this.sync; this.bump(); }
  use(low: boolean) { if (this.low !== low) { this.low = low; this.bump(); } }
  put(c: PaneChrome) { this.chrome = c; if (this.low) this.bump(); }
}
export interface SplitActs { /** Slide: mở chế độ tập trung, trình chiếu tại trang của vùng dưới */ focusAt?: (i: number) => void; save: (as: boolean) => void; close: () => void; focus: () => void; unfocus: () => void; newWindow: () => void; sbs: () => void; read: () => void; preview: () => void; dir: (d: SplitDir) => void; print: ShellProps['onPrint'] }

const none = () => () => undefined, zero = () => 0;
/** Khung chung của tài liệu: đang dùng vùng dưới thì lệnh, trạng thái, thu phóng lấy từ vùng đó. Vùng trên không phải vẽ lại. */
export function SplitShell({ host, ...p }: ShellProps & { host: SplitHost | null }) {
  useSyncExternalStore(host?.sub ?? none, host?.rev ?? zero);
  const c = host?.low ? host.chrome : null;
  const at = useRef(host); at.current = host; // Shell giữ hàm của lần dựng đầu
  const zoomAt = useRef((el: Element) => { const h = at.current; if (h) flushSync(() => h.use(!!el.closest('.writer-split'))); });
  return <Shell {...p} zoomKey={c ? 'low' : 'top'} onZoomAt={zoomAt.current} {...(c ? { ...c, ...(host!.own ? {} : { leftPane: c.leftPane || p.leftPane, rightPane: c.rightPane || p.rightPane }) } : {})} />;
}
/** Khung của vùng dưới: chỉ có trang, phần còn lại gửi lên khung chung */
export function PaneShell({ host, children, ...p }: ShellProps & { host: SplitHost }) {
  const { tabs, statusLeft, statusRight, zoom, setZoom, onUndo, onRedo, canUndo, canRedo, requestTab, leftPane, rightPane } = p;
  const c: PaneChrome = { tabs, statusLeft, statusRight, zoom, setZoom, onUndo, onRedo, canUndo, canRedo, requestTab, leftPane, rightPane, ...(host.own ? { tabAction: p.tabAction, onComments: p.onComments, printPreview: p.printPreview, printSettings: p.printSettings, onPrint: p.onPrint } : {}) };
  return <><PanePut host={host} c={c} />{children}</>;
}
function PanePut({ host, c }: { host: SplitHost; c: PaneChrome }) {
  const sent = useRef<PaneChrome | null>(null), raf = useRef(0);
  // sau khi vẽ xong mới báo khung chung vẽ theo; nhiều lần vẽ trong một khung hình gộp làm một
  sent.current = c;
  if (!raf.current) raf.current = requestAnimationFrame(() => { raf.current = 0; if (sent.current) host.put(sent.current); });
  return null;
}

export const SPLIT_MIN = 15;
/** Hai vùng và thanh ngang ở giữa. pct: phần chiều cao của vùng dưới. Kéo sát mép trên hoặc mép dưới thì bỏ chia (như Word), bấm đúp về giữa. */
/** Kiểu chia: trên và dưới, hoặc trái và phải (31/12/2026); nhớ lựa chọn lần trước */
export type SplitDir = 'stack' | 'side';
const DIR_KEY = 'poffice.splitDir';
export const savedSplitDir = (): SplitDir => { try { return localStorage.getItem(DIR_KEY) === 'side' ? 'side' : 'stack'; } catch { return 'stack'; } };
export const keepSplitDir = (d: SplitDir) => { try { localStorage.setItem(DIR_KEY, d); } catch { /* bỏ qua */ } };

export function SplitView({ pct, setPct, host, dir = 'stack', children }: { pct: number; setPct: (v: number) => void; host: SplitHost; dir?: SplitDir; children: ReactNode }) {
  const bar = useRef<HTMLDivElement>(null), side = dir === 'side', fit = (v: number) => Math.max(SPLIT_MIN, Math.min(100 - SPLIT_MIN, v));
  // trái và phải: vùng thứ hai đặt sát mép phải, phần có sẵn (thước, trang) chừa lề phải tương ứng
  useLayoutEffect(() => { const w = bar.current!.parentElement!; w.classList.toggle('split-side', side); w.style.setProperty('--split', pct + '%'); return () => { w.classList.remove('split-side'); w.style.removeProperty('--split'); }; }, [side, pct]);
  // cuộn đồng bộ: vùng đang cuộn đi bao nhiêu thì vùng kia đi bấy nhiêu, giữ khoảng cách hai chỗ đang xem
  useEffect(() => {
    const w = bar.current!.parentElement!, two = () => [w.querySelector<HTMLElement>(':scope > .writer-scroll'), w.querySelector<HTMLElement>(':scope > .writer-split .writer-scroll')] as const;
    const last = new WeakMap<Element, [number, number]>(), own = new WeakMap<Element, number>();
    const on = (e: Event) => {
      const [a, b] = two(), el = e.target as HTMLElement; if (!a || !b || (el !== a && el !== b)) return;
      const [y0, h0] = last.get(el) ?? [el.scrollTop, 0], y = el.scrollTop, h = el.scrollHeight; last.set(el, [y, h]);
      if (own.get(el) !== undefined && Math.abs(own.get(el)! - y) < 2) { own.delete(el); return; }
      if (!host.sync || h !== h0) return;
      const o = el === a ? b : a, dy = ((y - y0) * o.scrollHeight) / h, to = Math.max(0, Math.min(o.scrollHeight - o.clientHeight, o.scrollTop + dy)); if (Math.abs(to - o.scrollTop) < 0.5) return;
      o.scrollTop = to; own.set(o, o.scrollTop); last.set(o, [o.scrollTop, o.scrollHeight]);
    };
    w.addEventListener('scroll', on, { capture: true, passive: true }); return () => w.removeEventListener('scroll', on, true);
  }, [host]);
  // Slide: chạm chỗ nào của vùng trên cũng là dùng vùng trên (Writer tự báo từ trang)
  useEffect(() => {
    if (!host.own) return; const w = bar.current!.parentElement!;
    const on = (e: Event) => { if (!(e.target as Element).closest('.writer-split, .writer-split-bar, .show')) host.use(false); };
    w.addEventListener('pointerdown', on, true); w.addEventListener('focusin', on, true); return () => { w.removeEventListener('pointerdown', on, true); w.removeEventListener('focusin', on, true); };
  }, [host]);
  const drag = (e: React.PointerEvent) => {
    if (e.button) return;
    const el = bar.current!, box = el.parentElement!.getBoundingClientRect(), b = el.getBoundingClientRect(), off = side ? e.clientX - b.left - b.width / 2 : e.clientY - b.top - b.height / 2;
    e.preventDefault(); e.stopPropagation(); el.setPointerCapture(e.pointerId); el.classList.add('on');
    let raw = pct;
    const mv = (ev: PointerEvent) => { raw = (side ? (box.right - (ev.clientX - off)) / box.width : (box.bottom - (ev.clientY - off)) / box.height) * 100; setPct(fit(raw)); };
    const up = (ev: PointerEvent) => {
      el.removeEventListener('pointermove', mv); el.removeEventListener('pointerup', up); el.removeEventListener('pointercancel', up); el.classList.remove('on');
      if (ev.type === 'pointerup' && (raw < 5 || raw > 95)) host.act().close();
    };
    el.addEventListener('pointermove', mv); el.addEventListener('pointerup', up); el.addEventListener('pointercancel', up);
  };
  const key = (e: React.KeyboardEvent) => { const d = e.key === (side ? 'ArrowLeft' : 'ArrowUp') ? 5 : e.key === (side ? 'ArrowRight' : 'ArrowDown') ? -5 : 0; if (d) { e.preventDefault(); e.stopPropagation(); setPct(fit(pct + d)); } };
  return (
    <>
      <div ref={bar} className="writer-split-bar" role="separator" aria-orientation={side ? 'vertical' : 'horizontal'} aria-label="Thanh chia hai vùng xem" aria-valuenow={Math.round(100 - pct)} tabIndex={0} title="Kéo để đổi chỗ chia, bấm đúp để chia đều"
        onPointerDown={drag} onDoubleClick={() => setPct(50)} onKeyDown={key}><i /></div>
      <section className="writer-split" aria-label={side ? 'Vùng xem bên phải' : 'Vùng xem dưới'} style={side ? undefined : { height: `calc(${pct}% - 6px)` }} onPointerDownCapture={() => host.use(true)} onFocusCapture={() => host.use(true)}>{children}</section>
    </>
  );
}
