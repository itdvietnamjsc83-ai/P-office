/* =====================================================================
   Xem song song (Xem › Cửa sổ), dùng chung Writer, Sheet, Slide (31/12/2026, C22).
   Bấm lệnh → bảng chọn liệt kê mọi tài liệu đang mở: tab của cửa sổ này và của các cửa sổ khác. Hai cách hiện:
   1. Tab cùng cửa sổ: hai .doc-host nằm cạnh nhau (App.tsx), chung một Ribbon và một thanh trạng thái của tài liệu đang làm.
   2. Cửa sổ khác nhau: từng cửa sổ tự dời vào ô của mình trên màn hình (lệnh place_window của vỏ), thoát thì trả về vị trí, cỡ cũ.
   Các cửa sổ hỏi đáp và cuộn cùng nhau qua BroadcastChannel 'poffice-sbs'.
   ===================================================================== */
import { createContext, useContext, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { AppWindow, ArrowDownUp, Columns2, Copy, FolderOpen, PanelsLeftRight, Rows2, X } from 'lucide-react';
import { raw, rawA } from '../i18n/raw';
import { isMobileApp, manyWindows, placeWindow, tauri, tileArea, unplaceWindow } from './desktop';
import { keepSplitDir, savedSplitDir, type SplitDir } from './split-dir';
import type { DocApp, OpenDoc } from './DocTabs';
import { SESSION_ID } from './recovery';
import { APPS, sm, type Cmd } from './types';
import { Dialog, notify } from './ui';

/** Trạng thái cho nút trên Ribbon của ba ứng dụng */
/** Kiểu xếp: lr = trái và phải, tb = trên và dưới (nhớ lựa chọn lần trước) */
export type SbsDir = 'lr' | 'tb';
const savedDir = (): SbsDir => (savedSplitDir() === 'side' ? 'lr' : 'tb');
export type SbsApi = { on: boolean; sync: boolean; tip: string; /** mở bảng với mục Cùng tệp này chọn sẵn */ openSelf: () => void; /** chia ngay tệp đang làm theo kiểu này, không qua bảng */ splitSelf: (d: SbsDir) => void; /** đang chia trong một tệp: Cuộn đồng bộ áp cho hai vùng đó */ self?: { sync: boolean; toggleSync: () => void } | null; dir: SbsDir; setDir: (d: SbsDir) => void; toggle: () => void; toggleSync: () => void; reset: () => void };
export const SbsCtx = createContext<SbsApi>({ on: false, sync: true, tip: '', openSelf: () => undefined, splitSelf: () => undefined, dir: 'lr', setDir: () => undefined, toggle: () => undefined, toggleSync: () => undefined, reset: () => undefined });
/** Chia trong cùng một tệp: từng ứng dụng đăng ký cách của mình, bảng Chia màn hình gọi */
export type SelfSplit = { start: (dir: SbsDir, sync?: boolean) => void; stop: () => void };
const SELF = new Map<number, SelfSplit>();
export function useSelfSplit(docId: number | undefined, s: SelfSplit) {
  const r = useRef(s); r.current = s;
  useEffect(() => { if (docId === undefined) return; SELF.set(docId, { start: (d, y) => r.current.start(d, y), stop: () => r.current.stop() }); return () => { SELF.delete(docId); }; }, [docId]);
}
type Choice = { self: boolean; tab: number | null; wins: Member[]; into: boolean; sync: boolean };
export const useSbs = () => useContext(SbsCtx);
/** Ba nút của nhóm Cửa sổ, giống nhau ở ba ứng dụng: mỗi phần tử là một hàng */
export const sbsRibbon = (s: SbsApi): Cmd[][] => [
  [sm({ id: 'sbs', label: 'Xem song song', icon: Columns2, active: s.on, tip: s.tip, onClick: s.toggle, menu: () => [
    { label: 'Chia dọc', icon: <Columns2 size={16} />, checked: s.dir === 'lr', onClick: () => s.setDir('lr') },
    { label: 'Chia ngang', icon: <Rows2 size={16} />, checked: s.dir === 'tb', onClick: () => s.setDir('tb') },
  ] })],
  [sm({ id: 'sbssync', label: 'Cuộn đồng bộ', icon: ArrowDownUp, active: s.self ? s.self.sync : s.on && s.sync, disabled: !s.on && !s.self, tip: 'Cuộn các vùng đang xem cùng lúc. Bấm lần nữa để cuộn riêng', onClick: () => (s.self ?? s).toggleSync() })],
  [sm({ id: 'sbsreset', label: 'Đặt lại vị trí cửa sổ', icon: PanelsLeftRight, disabled: !s.on, tip: 'Chia đều các tài liệu đang xem song song', onClick: s.reset })],
];

/** Nút Chia đôi của Writer, Slide: bấm mở bảng Chia màn hình với Cùng tệp này chọn sẵn, mũi tên chia ngay; đang chia thì bấm để bỏ */
export const splitCmd = (s: SbsApi, link: object | null | undefined, dir: SplitDir, toggle: () => void): Cmd => sm({
  id: 'split', label: link ? 'Bỏ chia' : 'Chia đôi', icon: dir === 'side' ? Columns2 : Rows2, active: !!link, tip: link ? 'Về một vùng xem' : 'Xem hai chỗ của cùng một tệp, hoặc chọn tệp khác để xem cạnh nhau',
  onClick: () => (link ? toggle() : s.openSelf()), menu: () => [
    { label: 'Chia ngang', icon: <Rows2 size={16} />, checked: dir === 'stack', onClick: () => s.splitSelf('tb') },
    { label: 'Chia dọc', icon: <Columns2 size={16} />, checked: dir === 'side', onClick: () => s.splitSelf('lr') },
    ...(link ? [{ sep: true }, { label: 'Bỏ chia', icon: <X size={16} />, onClick: toggle }] : []),
  ],
});

type DocInfo = { id: number; name: string; app: DocApp; dirty: boolean; active: boolean };
type WinInfo = { win: string; born: number; docs: DocInfo[] };
type Member = { win: string; doc: number; name: string };
type Group = { id: string; dir: SbsDir; members: Member[] };
type Msg =
  | { t: 'who'; from: string }
  | ({ t: 'here'; to: string } & WinInfo)
  | { t: 'start'; from: string; g: Group; sync: boolean; area: Area }
  | { t: 'end'; id: string }
  | { t: 'bye'; id: string; win: string }
  | { t: 'sync'; id: string; on: boolean }
  | { t: 'tile'; id: string; dir: SbsDir; area: Area }
  | { t: 'scroll'; id: string; from: string; app: string; dx: number; dy: number }
  | { t: 'ask'; to: string; from: string; doc: number }
  | { t: 'give'; to: string; token: string | null }
  | { t: 'got'; to: string; doc: number; ok: boolean };
type Area = { x: number; y: number; w: number; h: number };

const chan = typeof BroadcastChannel === 'undefined' ? null : new BroadcastChannel('poffice-sbs');
const send = (m: Msg) => chan?.postMessage(m);
const BORN = Date.now();
/** Bảng tối đa bốn tài liệu cùng lúc, như xếp cửa sổ của Office */
const MAX = 4;
const Badge = ({ app }: { app: DocApp }) => <span className="dt-badge" style={{ background: APPS[app].accent }}>{APPS[app].short}</span>;

/** Hỏi mọi cửa sổ P.Office khác đang mở tài liệu nào */
async function askWindows(): Promise<WinInfo[]> {
  if (!chan || !manyWindows()) return [];
  const got = new Map<string, WinInfo>();
  const on = (e: MessageEvent<Msg>) => { const m = e.data; if (m.t === 'here' && m.to === SESSION_ID) got.set(m.win, m); };
  chan.addEventListener('message', on);
  send({ t: 'who', from: SESSION_ID });
  await new Promise((r) => setTimeout(r, 200));
  chan.removeEventListener('message', on);
  return [...got.values()].filter((w) => w.docs.length).sort((a, b) => a.born - b.born);
}

/* ---------- xếp cửa sổ ---------- */
/** Ô thứ i khi xếp n cửa sổ: hai, ba cửa sổ thành cột (trái và phải) hoặc hàng (trên và dưới); bốn cửa sổ thành lưới 2 × 2 */
export function slot(i: number, n: number, a: Area, dir: SbsDir): Area {
  const cols = n > 3 ? 2 : dir === 'tb' ? 1 : n, rows = Math.ceil(n / cols);
  const w = Math.floor(a.w / cols), h = Math.floor(a.h / rows);
  return { x: a.x + (i % cols) * w, y: a.y + Math.floor(i / cols) * h, w, h };
}
const screenArea = (): Area => { const s = window.screen as Screen & { availLeft?: number; availTop?: number }; return { x: s.availLeft ?? 0, y: s.availTop ?? 0, w: s.availWidth, h: s.availHeight }; };
/** bản web: trình duyệt chỉ cho dời cửa sổ do phần mềm mở */
const isWeb = () => !tauri() && !isMobileApp();
/** vùng xếp: bản cài đặt hỏi vỏ (điểm ảnh thật của màn hình đang dùng), bản web theo màn hình của trình duyệt */
const area4 = async (): Promise<Area> => { if (isWeb()) return screenArea(); const [x, y, w, h] = await tileArea(); return { x, y, w, h }; };
let before: Area | null = null;
/** Cửa sổ này tự dời vào ô của mình (mỗi cửa sổ tự làm: hai cửa sổ có thể thuộc hai tiến trình) */
function place(g: Group, area: Area, lead: boolean) {
  const i = g.members.findIndex((m) => m.win === SESSION_ID); if (i < 0) return;
  const s = slot(i, g.members.length, area, g.dir);
  // cửa sổ đang bấm dời sau cùng để vẫn nằm trên và giữ bàn phím
  if (!isWeb()) { setTimeout(() => void placeWindow(s, lead).catch((e) => { console.error(e); notify('Chưa xếp được cửa sổ này. Chọn “Đưa vào cửa sổ này” để xem song song.'); }), lead ? 350 : 0); return; }
  before ??= { x: window.screenX, y: window.screenY, w: window.outerWidth, h: window.outerHeight };
  try { window.moveTo(s.x, s.y); window.resizeTo(s.w, s.h); } catch { /* trình duyệt không cho */ }
}
function unplace() {
  const b = before; before = null;
  if (!isWeb()) { void unplaceWindow().catch((e) => console.error(e)); return; }
  if (b) try { window.resizeTo(b.w, b.h); window.moveTo(b.x, b.y); } catch { /* trình duyệt không cho */ }
}

/* ---------- cuộn đồng bộ ---------- */
const MAIN = '.writer-scroll, .sheet-scroll:not(.idle)';
/** Vùng cuộn chính của các tài liệu đang hiện trong cửa sổ này (Slide không cuộn trang chiếu nên không tham gia) */
const mains = () => Array.from(document.querySelectorAll<HTMLElement>('.doc-host.act, .doc-host.vis')).map((h) => h.querySelector<HTMLElement>(MAIN)).filter((x): x is HTMLElement => !!x);
const kind = (e: HTMLElement) => (e.classList.contains('sheet-scroll') ? 'sheet' : 'writer');

export type SbsHost = {
  docs: OpenDoc[]; active: number | 'center';
  setActive: (id: number) => void;
  /** ghi nội dung tab để cửa sổ khác nhận */
  pack: (id: number) => Promise<string | null>;
  take: (token: string) => Promise<number | null>;
  /** bỏ tab đã chuyển đi; hết tab thì đóng cửa sổ */
  drop: (id: number) => void;
  /** chọn tệp rồi mở, trả về tab mới (null: đã hủy hoặc mở ở cửa sổ khác) */
  openOther: () => Promise<number | null>;
  off?: boolean;
};
export type Pair = { l: number; r: number };

export function useSideBySide(h: SbsHost) {
  const hr = useRef(h); hr.current = h;
  const [board, setBoard] = useState<'' | 'self' | 'other'>('');
  const [pair, setPair] = useState<Pair | null>(null);
  const [ratio, setRatio] = useState(50);
  const [group, setGroup] = useState<Group | null>(null);
  const [sync, setSync] = useState(true);
  const [dir, setDirSt] = useState<SbsDir>(savedDir);
  const keepDir = (d: SbsDir) => { setDirSt(d); keepSplitDir(d === 'lr' ? 'side' : 'stack'); };
  const gr = useRef(group); gr.current = group;
  const pr = useRef(pair); pr.current = pair;
  const quiet = useRef(0);

  const endGroup = (tell: boolean) => {
    const g = gr.current; if (!g) return;
    gr.current = null; setGroup(null); unplace();
    if (tell) send({ t: 'end', id: g.id });
  };
  const startPair = (a: number, b: number, sync = true) => {
    const d = hr.current.docs, x = d.find((k) => k.id === a), y = d.find((k) => k.id === b); if (!x || !y) return;
    setRatio(50);
    SELF.get(a)?.stop(); SELF.get(b)?.stop(); setPair({ l: a, r: b }); setSync(sync); hr.current.setActive(a);
  };
  const startGroup = async (others: Member[], dir: SbsDir, sync: boolean) => {
    const area = await area4().catch(screenArea);
    const d = hr.current.docs.find((k) => k.id === hr.current.active); if (!d) return;
    const g: Group = { id: SESSION_ID + Date.now().toString(36), dir, members: [{ win: SESSION_ID, doc: d.id, name: d.name }, ...others] };
    gr.current = g; setGroup(g); setSync(sync);
    send({ t: 'start', from: SESSION_ID, g, sync, area });
    place(g, area, true);
  };
  /** Đưa tài liệu của cửa sổ khác vào cửa sổ này; tab bên kia chỉ đóng khi đã mở được ở đây */
  const bringIn = async (m: Member, sync: boolean) => {
    const cur = hr.current.active; if (typeof cur !== 'number' || !chan) return;
    const token = await new Promise<string | null>((res) => {
      const on = (e: MessageEvent<Msg>) => { if (e.data.t === 'give' && e.data.to === SESSION_ID) end(e.data.token); };
      const end = (t: string | null) => { clearTimeout(tm); chan.removeEventListener('message', on); res(t); };
      const tm = setTimeout(() => end(null), 20000);
      chan.addEventListener('message', on);
      send({ t: 'ask', to: m.win, from: SESSION_ID, doc: m.doc });
    });
    const id = token ? await hr.current.take(token) : null;
    send({ t: 'got', to: m.win, doc: m.doc, ok: id !== null });
    if (id === null) { notify(`Chưa chuyển được “${m.name}”. Tệp vẫn ở cửa sổ kia.`); return; }
    later(cur, id, sync);
  };
  /** tab vừa mở: chờ danh sách tài liệu có tab đó rồi mới ghép */
  const later = (a: number, b: number, sync = true) => {
    let n = 0;
    const go = () => { if (hr.current.docs.some((d) => d.id === b)) startPair(a, b, sync); else if (n++ < 60) setTimeout(go, 50); };
    setTimeout(go, 0);
  };
  const exit = () => { setPair(null); endGroup(true); };

  /* hỏi đáp với cửa sổ khác */
  useEffect(() => {
    if (!chan || h.off) return;
    const on = (e: MessageEvent<Msg>) => {
      const m = e.data, me = hr.current, g = gr.current;
      switch (m.t) {
        case 'who': send({ t: 'here', to: m.from, win: SESSION_ID, born: BORN, docs: me.docs.map((d) => ({ id: d.id, name: d.name, app: d.app, dirty: !!d.dirty, active: d.id === me.active })) }); break;
        case 'start': {
          const mine = m.g.members.find((x) => x.win === SESSION_ID); if (!mine) break;
          if (g) send({ t: 'bye', id: g.id, win: SESSION_ID });
          gr.current = m.g; setGroup(m.g); setDirSt(m.g.dir); setSync(m.sync); setBoard(''); quiet.current = Date.now() + 400;
          if (me.docs.some((d) => d.id === mine.doc)) me.setActive(mine.doc);
          place(m.g, m.area, false);
          break;
        }
        case 'end': if (g?.id === m.id) endGroup(false); break;
        case 'bye': {
          if (g?.id !== m.id) break;
          const left = g.members.filter((x) => x.win !== m.win);
          if (left.length > 1) { gr.current = { ...g, members: left }; setGroup(gr.current); }
          else { endGroup(false); notify('Đã tắt Xem song song vì cửa sổ kia đã đóng.'); }
          break;
        }
        case 'sync': if (g?.id === m.id) setSync(m.on); break;
        case 'tile': if (g?.id === m.id) { const n = { ...g, dir: m.dir }; gr.current = n; setGroup(n); setDirSt(m.dir); place(n, m.area, false); } break;
        case 'scroll': if (g?.id === m.id && syncRef.current) for (const el of mains()) push(el, m.dy, m.app === 'sheet' && kind(el) === 'sheet' ? m.dx : 0); break;
        case 'ask': if (m.to === SESSION_ID) void me.pack(m.doc).catch(() => null).then((token) => send({ t: 'give', to: m.from, token })); break;
        case 'got': if (m.to === SESSION_ID && m.ok) me.drop(m.doc); break;
      }
    };
    chan.addEventListener('message', on);
    const bye = () => { if (gr.current) send({ t: 'bye', id: gr.current.id, win: SESSION_ID }); };
    window.addEventListener('pagehide', bye);
    return () => { chan.removeEventListener('message', on); window.removeEventListener('pagehide', bye); };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  /* đóng một trong hai tài liệu: tắt xem song song */
  useEffect(() => {
    if (!pair) return;
    if ([pair.l, pair.r].every((i) => h.docs.some((d) => d.id === i))) return;
    setPair(null); notify('Đã tắt Xem song song vì một tài liệu đã đóng.');
  }, [pair, h.docs]);

  /* cuộn cùng một lượng */
  const syncRef = useRef(sync); syncRef.current = sync;
  const last = useRef(new WeakMap<HTMLElement, [number, number]>()), exp = useRef(new WeakMap<HTMLElement, [number, number]>());
  const push = (el: HTMLElement, dy: number, dx: number) => {
    const t = el.scrollTop, l = el.scrollLeft;
    el.scrollTop += dy; if (dx) el.scrollLeft += dx;
    if (Math.abs(el.scrollTop - t) < 0.5 && Math.abs(el.scrollLeft - l) < 0.5) return;
    const now: [number, number] = [el.scrollTop, el.scrollLeft]; exp.current.set(el, now); last.current.set(el, now);
  };
  const pairOn = !!pair && (h.active === pair.l || h.active === pair.r);
  useEffect(() => {
    if (!pairOn && !group) return;
    last.current = new WeakMap(); exp.current = new WeakMap(); quiet.current = Math.max(quiet.current, Date.now() + 150);
    const mark = () => { for (const el of mains()) last.current.set(el, [el.scrollTop, el.scrollLeft]); };
    const raf = requestAnimationFrame(mark);
    const on = (e: Event) => {
      const el = e.target as HTMLElement; if (!(el instanceof HTMLElement) || !el.matches(MAIN)) return;
      const all = mains(); if (!all.includes(el)) return;
      const now: [number, number] = [el.scrollTop, el.scrollLeft], was = last.current.get(el), ex = exp.current.get(el);
      last.current.set(el, now); exp.current.delete(el);
      if (!was || (ex && Math.abs(ex[0] - now[0]) < 2 && Math.abs(ex[1] - now[1]) < 2) || !syncRef.current || Date.now() < quiet.current) return;
      const dy = now[0] - was[0], dx = kind(el) === 'sheet' ? now[1] - was[1] : 0; if (!dy && !dx) return;
      for (const o of all) if (o !== el) push(o, dy, kind(o) === 'sheet' ? dx : 0);
      if (gr.current) send({ t: 'scroll', id: gr.current.id, from: SESSION_ID, app: kind(el), dx, dy });
    };
    document.addEventListener('scroll', on, true);
    return () => { cancelAnimationFrame(raf); document.removeEventListener('scroll', on, true); };
    // không phụ thuộc tài liệu đang làm: chạm sang vùng kia rồi vuốt ngay mà đặt lại từ đầu thì đoạn vuốt đầu bị bỏ, hai vùng lệch nhau
  }, [pairOn, pair?.l, pair?.r, group]); // eslint-disable-line react-hooks/exhaustive-deps

  const retile = (d: SbsDir) => { const g = gr.current; if (!g) return; const n = { ...g, dir: d }; gr.current = n; setGroup(n); void area4().catch(screenArea).then((area) => { send({ t: 'tile', id: n.id, dir: d, area }); place(n, area, true); }); };
  const on = pairOn || !!group;
  const names = () => [...(pair ? [pair.l === h.active ? pair.r : pair.l].map((i) => h.docs.find((d) => d.id === i)?.name ?? '') : []), ...(group?.members.filter((m) => m.win !== SESSION_ID).map((m) => m.name) ?? [])].filter(Boolean).map((n) => `“${n}”`).join(', ');
  const api: SbsApi = {
    on, sync,
    tip: on ? `Đang xem song song với ${names()} – bấm để tắt` : 'Chọn các tệp đang mở, kể cả ở cửa sổ khác, để xem cạnh nhau',
    toggle: () => (on ? exit() : setBoard('other')),
    openSelf: () => setBoard('self'),
    splitSelf: (d) => { const me = hr.current.active; if (typeof me !== 'number') return; keepDir(d); setPair(null); SELF.get(me)?.start(d); },
    toggleSync: () => { const v = !sync; setSync(v); if (group) send({ t: 'sync', id: group.id, on: v }); },
    reset: () => { setRatio(50); retile(dir); },
    dir, setDir: (d) => { keepDir(d); if (d !== dir) { setRatio(50); retile(d); } },
  };
  const dialog = board && typeof h.active === 'number' && (
    <Board cur={h.active} docs={h.docs} self={SELF.get(h.active) ?? null} first={board} dir={dir} setDir={keepDir} onClose={() => setBoard('')}
      onOpen={async () => { const cur = hr.current.active; const id = await hr.current.openOther(); if (id !== null && typeof cur === 'number') { setBoard(''); later(cur, id); } }}
      onOk={(c) => { setBoard(''); const me = hr.current.active as number;
        if (c.self) { setPair(null); SELF.get(me)?.start(dir, c.sync); return; }
        if (c.into && c.wins[0]) { void bringIn(c.wins[0], c.sync); return; }
        if (c.tab !== null) startPair(me, c.tab, c.sync); if (c.wins.length) void startGroup(c.wins, dir, c.sync); }} />
  );
  return { api, pair: pairOn ? pair : null, ratio, setRatio, endPair: () => setPair(null), dialog };
}

/** Bảng Chia màn hình: chia dọc hay chia ngang, rồi chọn cùng một tệp, tab khác hoặc tài liệu ở cửa sổ khác */
function Board(p: { cur: number; docs: OpenDoc[]; self: SelfSplit | null; first: 'self' | 'other'; dir: SbsDir; setDir: (d: SbsDir) => void; onClose: () => void; onOpen: () => void; onOk: (r: Choice) => void }) {
  const [wins, setWins] = useState<WinInfo[] | null>(null);
  const [self, setSelf] = useState(p.first === 'self' && !!p.self);
  const [tab, setTab] = useState<number | null>(null);
  const [pick, setPick] = useState<Record<string, number>>({});
  const [into, setInto] = useState(false);
  const [sync, setSync] = useState<boolean | null>(null);
  const touched = useRef(p.first === 'self');
  useEffect(() => {
    let live = true;
    const run = async () => { const w = await askWindows(); if (live) setWins((old) => (JSON.stringify(old) === JSON.stringify(w) ? old : w)); };
    void run(); const t = window.setInterval(run, 1500);
    return () => { live = false; clearInterval(t); };
  }, []);
  const mine = p.docs.filter((d) => d.id !== p.cur), cur = p.docs.find((d) => d.id === p.cur)!;
  // chỉ có một tài liệu khác: đánh dấu sẵn, bấm nút là xem ngay
  useEffect(() => {
    if (touched.current || !wins) return;
    const n = mine.length + wins.reduce((s, w) => s + w.docs.length, 0); if (n !== 1) return;
    if (mine.length) setTab(mine[0].id); else setPick({ [wins[0].win]: wins[0].docs[0].id });
  }, [wins, mine.length]); // eslint-disable-line react-hooks/exhaustive-deps
  const chosen: Member[] = (wins ?? []).flatMap((w) => { const d = w.docs.find((x) => x.id === pick[w.win]); return d ? [{ win: w.win, doc: d.id, name: d.name }] : []; });
  const total = 1 + (tab !== null ? 1 : 0) + chosen.length;
  // cùng một tệp để tham chiếu hai chỗ khác nhau: mặc định cuộn riêng; hai tài liệu: mặc định cuộn cùng nhau
  const syncOn = sync ?? !self;
  const full = () => notify(`Xem song song tối đa ${MAX} tài liệu.`);
  const setSelfTo = () => { touched.current = true; setSelf(!self); setTab(null); setPick({}); };
  const setTabTo = (id: number) => { touched.current = true; const v = tab === id ? null : id; if (v !== null && tab === null && total >= MAX) return full(); setSelf(false); setTab(v); if (into && v !== null) setPick({}); };
  const setWinTo = (w: string, id: number) => {
    touched.current = true;
    if (pick[w] === id) { const { [w]: _x, ...rest } = pick; setPick(rest); return; }
    if (pick[w] === undefined && total >= MAX) return full();
    setSelf(false); if (into) { setTab(null); setPick({ [w]: id }); } else setPick({ ...pick, [w]: id });
  };
  const go = (c: Partial<Choice>) => p.onOk({ self: false, tab: null, wins: [], into, sync: syncOn, ...c });
  const row = (k: string, app: DocApp, name: string, on: boolean, set: () => void, only: () => void, note?: string) => (
    <label key={k} className={'sbs-doc' + (on ? ' on' : '')} title={rawA(name)} onDoubleClick={only}>
      <input type="checkbox" checked={on} onChange={set} aria-label={rawA(name)} />
      <Badge app={app} /><span className="sbs-name">{raw(name)}</span>{note && <span className="muted small">{note}</span>}
    </label>
  );
  const kind = (d: SbsDir, title: string, sub: string) => (
    <button key={d} className={'sbs-kind' + (p.dir === d ? ' on' : '')} role="radio" aria-checked={p.dir === d} onClick={() => p.setDir(d)}>
      <span className={'sbs-pic ' + d} aria-hidden="true"><i /><i /></span><span><b>{title}</b><span className="small">{sub}</span></span>
    </button>
  );
  return (
    <Dialog title="Chia màn hình" width={520} onClose={p.onClose} footer={<>
      <button className="btn" onClick={p.onOpen}><FolderOpen size={14} /> Mở tài liệu khác…</button><span className="spacer" />
      <button className="btn" onClick={p.onClose}>Hủy</button>
      <button className="btn primary" disabled={!self && total < 2} onClick={() => go({ self, tab, wins: chosen })}>Chia màn hình</button>
    </>}>
      <div className="sbs-kinds" role="radiogroup" aria-label="Kiểu chia">{kind('lr', 'Chia dọc', 'Bên trái và bên phải')}{kind('tb', 'Chia ngang', 'Bên trên và bên dưới')}</div>
      <div className="sbs-board">
        {p.self && <section aria-label="Cùng tệp này"><h4><Copy size={14} /> Cùng tệp này</h4>
          {row('self', cur.app, cur.name, self, setSelfTo, () => go({ self: true }), 'Xem hai chỗ của một tệp')}</section>}
        <section aria-label="Tab khác trong cửa sổ này"><h4><Columns2 size={14} /> Tab khác trong cửa sổ này</h4>
          {mine.map((d) => row('t' + d.id, d.app, d.name, tab === d.id, () => setTabTo(d.id), () => go({ tab: d.id }), d.dirty ? 'Chưa lưu' : undefined))}
          {!mine.length && <p className="muted small">Chưa có tài liệu nào khác đang mở.</p>}</section>
        {(wins ?? []).map((w, i) => <section key={w.win} aria-label={`Cửa sổ ${i + 2}`}><h4><AppWindow size={14} /> {`Cửa sổ ${i + 2}`}</h4>
          {w.docs.map((d) => row(w.win + d.id, d.app, d.name, pick[w.win] === d.id, () => setWinTo(w.win, d.id), () => go({ wins: [{ win: w.win, doc: d.id, name: d.name }] }), d.dirty ? 'Chưa lưu' : undefined))}</section>)}
        {!manyWindows() ? null : !wins ? <p className="muted small">Đang tìm các cửa sổ khác…</p> : !wins.length && <section aria-label="Cửa sổ khác"><h4><AppWindow size={14} /> Cửa sổ khác</h4><p className="muted small">Chưa có cửa sổ nào khác đang mở.</p></section>}
      </div>
      {(wins?.length ?? 0) > 0 && (
        <div className="opt-row sbs-how"><span>Cửa sổ khác</span><div className="seg">
          <button className={into ? '' : 'on'} aria-pressed={!into} title="Mỗi tài liệu vẫn ở cửa sổ của nó, các cửa sổ được xếp cạnh nhau trên màn hình" onClick={() => setInto(false)}><AppWindow size={14} /> Xếp cửa sổ cạnh nhau</button>
          <button className={into ? 'on' : ''} aria-pressed={into} title="Chuyển tài liệu sang cửa sổ này rồi chia đôi màn hình" onClick={() => { setInto(true); if (chosen.length) { setTab(null); setPick({ [chosen[0].win]: chosen[0].doc }); } }}><Columns2 size={14} /> Đưa vào cửa sổ này</button>
        </div></div>
      )}
      <label className="chk sbs-sync"><input type="checkbox" checked={syncOn} onChange={(e) => setSync(e.target.checked)} /> Cuộn đồng bộ các vùng</label>
    </Dialog>
  );
}

/** Khung chia của hai tab: đo vùng làm việc của tài liệu đang làm để tài liệu kia nằm đúng cạnh nó */
export function SbsFrame(p: { pair: Pair; dir: SbsDir; active: number | 'center'; docs: OpenDoc[]; sync: boolean; setRatio: (r: number) => void; onSync: () => void; onClose: () => void; setActive: (id: number) => void }) {
  const box = useRef<HTMLDivElement>(null);
  const [drag, setDrag] = useState(false);
  useLayoutEffect(() => {
    const frame = box.current?.parentElement, ws = frame?.querySelector<HTMLElement>('.doc-host.act .workspace'); if (!frame || !ws) return;
    const put = () => {
      // vùng chung của hai tài liệu = vùng làm việc cộng phần lề đang chừa cho tài liệu kia
      const f = frame.getBoundingClientRect(), r = ws.getBoundingClientRect(), k = f.width / frame.offsetWidth || 1, c = getComputedStyle(ws), mt = parseFloat(c.marginTop) || 0, mb = parseFloat(c.marginBottom) || 0;
      frame.style.setProperty('--sbs-top', (r.top - f.top) / k - mt + 'px');
      frame.style.setProperty('--sbs-h', r.height / k + mt + mb + 'px');
    };
    put();
    const ro = new ResizeObserver(put); ro.observe(ws); ro.observe(frame);
    for (const e of Array.from(ws.parentElement!.children)) if (e !== ws) ro.observe(e);
    return () => ro.disconnect();
  }, [p.active, p.pair, p.dir]);
  const name = (id: number) => p.docs.find((d) => d.id === id);
  const tb = p.dir === 'tb', at = (x: number, y: number) => { const r = box.current!.getBoundingClientRect(); p.setRatio(Math.max(20, Math.min(80, (tb ? (y - r.top) / r.height : (x - r.left) / r.width) * 100))); };
  const bar = (id: number, side: 'l' | 'r') => { const d = name(id); return d && (
    <div className={'sbs-bar ' + side + (p.active === id ? ' on' : '')} style={{ '--acc': APPS[d.app].accent } as React.CSSProperties} onPointerDown={(e) => { if (!(e.target as Element).closest('button')) p.setActive(id); }}>
      <Badge app={d.app} /><b title={rawA(d.name)}>{raw(d.name)}</b><span className="spacer" />
      {side === 'r' && <button className={'btn icon' + (p.sync ? ' on' : '')} title="Cuộn đồng bộ" aria-label="Cuộn đồng bộ" aria-pressed={p.sync} onClick={p.onSync}><ArrowDownUp size={14} /></button>}
      {side === 'r' && <button className="btn icon" title="Tắt Xem song song" aria-label="Tắt Xem song song" onClick={p.onClose}><X size={14} /></button>}
    </div>
  ); };
  return (
    <div className={'sbs-frame' + (drag ? ' drag' : '')} ref={box} role="region" aria-label="Xem song song">
      {bar(p.pair.l, 'l')}{bar(p.pair.r, 'r')}
      <div className="sbs-split" role="separator" aria-orientation={tb ? 'horizontal' : 'vertical'} aria-label="Đường chia hai tài liệu" title={tb ? 'Kéo để đổi chiều cao, bấm đúp để chia đều' : 'Kéo để đổi độ rộng, bấm đúp để chia đều'}
        onPointerDown={(e) => { e.preventDefault(); e.currentTarget.setPointerCapture(e.pointerId); setDrag(true); }}
        onPointerMove={(e) => { if (drag) at(e.clientX, e.clientY); }} onPointerUp={() => setDrag(false)} onPointerCancel={() => setDrag(false)} onDoubleClick={() => p.setRatio(50)} />
    </div>
  );
}
