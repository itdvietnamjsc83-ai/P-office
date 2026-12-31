import { raw } from '../../i18n/raw';
import { inlineDeep } from '../../shell/blobs';
import { useEffect, useMemo, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight, Pen, Grid3x3, MoreHorizontal, Timer, Highlighter, Eraser, Crosshair, Trash2, Pause, Play, RotateCcw, X } from 'lucide-react';
import { animStyle, autoFirst, expand, timeline, type ShowSetup, type SlideT, type Stroke } from './model';
import { InkLayer, SlideView, sizeOf, type Deck } from './SlideView';
import { enterShowFullscreen, openExternalUrl } from '../../shell/desktop';
import { SHOW_HOOK, blobUrlOf, mediaApi } from './media-ui';
import type { Shape } from './model';
import { closeAudience, openAudience, showLink, syncAudience, type ShowKey, type ShowLink, type ShowState } from './show-link';

type Tool = 'none' | 'pen' | 'hl' | 'laser' | 'eraser';
const PEN_COLORS = ['#dc2626', '#2563eb', '#16a34a', '#facc15', '#000000', '#ffffff'];

/** chia màn hình người thuyết trình: bề rộng, bề cao dành cho trang đang chiếu và trang tiếp theo (px) */
function pvFrame(w: number, h: number) {
  const tight = w < 700 || h < 500, pad = tight ? 10 : 20, gap = tight ? 12 : 20, stack = w / h < 1.25, chrome = tight ? 84 : 100; // hàng đồng hồ và hàng nút
  const mainW = stack ? w - 2 * pad : w * 0.6, row = stack && w >= 600;
  const sideW = stack ? (row ? (w - 2 * pad - gap) * 0.42 : (w - 2 * pad) * 0.5) : w - 2 * pad - gap - mainW;
  return { stack, row, tight, mainW, mainH: stack ? h * 0.5 : h - chrome - 2 * pad, sideW, nextH: stack ? h * 0.3 : h * 0.4 };
}

export function SlideShow({ slides, deck, start, presenter: presenter0, setup, onExit, audience, order, rehearse }: {
  slides: SlideT[]; deck: Deck; start: number; presenter: boolean; setup: ShowSetup;
  onExit: (i: number, ink: Record<string, Stroke[]> | null, /** diễn tập: số giây của từng trang (theo số thứ tự) */ times?: Record<number, number>) => void;
  /** trình chiếu tùy chỉnh: các trang và thứ tự */ order?: number[]; /** diễn tập thời gian */ rehearse?: boolean;
  /** cửa sổ khán giả (màn hình thứ hai): chỉ hiện trang chiếu, nhận trạng thái từ cửa sổ người thuyết trình */
  audience?: ShowLink;
}) {
  /* hai màn hình: có màn hình thứ hai thì mở cửa sổ khán giả ở đó, cửa sổ này thành chế độ người thuyết trình */
  const [dual, setDual] = useState<{ id: string; link: ShowLink } | null>(null);
  const linkRef = useRef<{ id: string; link: ShowLink } | null>(null);
  const presenter = !audience && (presenter0 || !!dual);
  const [notesFs, setNotesFs] = useState(() => +(localStorage.getItem('poffice.pvNotesFs') ?? 0) || 20);
  const [clock, setClock] = useState(() => new Date());
  /** trang ẩn được mở qua liên kết: chen vào đúng chỗ của nó trong lượt trình chiếu */
  const [extra, setExtra] = useState(-1);
  const listOf = (ex: number) => order ? order.map((i) => ({ s: slides[i], i })).filter((x, k, a) => x.s && (setup.showHidden || !x.s.hidden || a.every((y) => !y.s || y.s.hidden))) : slides.map((s, i) => ({ s, i })).filter((x) => setup.showHidden || !x.s.hidden || x.i === start || x.i === ex);
  const visible = useMemo(() => listOf(extra), [slides, setup.showHidden, start, extra]); // eslint-disable-line react-hooks/exhaustive-deps
  const [pos, setPos] = useState(Math.max(0, visible.findIndex((x) => x.i === start)));
  const [screen, setScreen] = useState<'' | 'black' | 'white'>('');
  const [ended, setEnded] = useState(false);
  const [grid, setGrid] = useState(false);
  const [tool, setTool] = useState<Tool>('none');
  const [color, setColor] = useState('#dc2626');
  const [menu, setMenu] = useState<'' | 'pen' | 'more'>('');
  const [ink, setInk] = useState<Record<string, Stroke[]>>({});
  const [laser, setLaser] = useState<[number, number] | null>(null);
  const [askInk, setAskInk] = useState(false);
  /** S: dừng/tiếp tục tự chuyển trang; hint: gợi ý phím chỉ hiện vài giây đầu */
  const [paused, setPaused] = useState(false);
  const [hint, setHint] = useState(true);
  useEffect(() => { const t = setTimeout(() => setHint(false), 4000); return () => clearTimeout(t); }, []);
  const [elapsed, setElapsed] = useState(0);
  const [w, setW] = useState(window.innerWidth);
  const [h, setH] = useState(window.innerHeight);
  const typed = useRef('');
  const drawing = useRef<Stroke | null>(null);
  const cur = visible[pos];
  const anims = useMemo(() => expand(cur.s), [cur.s]);
  const tl = useMemo(() => timeline(anims), [anims]);
  const [played, setPlayed] = useState(autoFirst(anims) ? 1 : 0);
  /* video/âm thanh như PowerPoint: Tự động phát khi vào trang; Theo trình tự bấm = thêm lần bấm sau các hiệu ứng; Khi bấm vào = bấm vào hình */
  const seqMedia = useMemo(() => cur.s.shapes.filter((sh) => sh.media?.start === 'seq'), [cur.s]);
  const [mStep, setMStep] = useState(0);
  /** âm thanh Phát qua các trang chiếu: phát ở lớp trình chiếu, không dừng khi chuyển trang */
  const [bgAudio, setBgAudio] = useState<Shape[]>([]);
  const bgRefs = useRef(new Map<string, HTMLAudioElement>());
  useEffect(() => {
    SHOW_HOOK.across = (sh, play) => {
      const el = bgRefs.current.get(sh.id);
      // quay lại trang có nhạc nền đang phát thì để nguyên: không dừng, không phát thêm luồng thứ hai
      if (el) { const on = play === 'toggle' ? el.paused : play; if (on && el.paused) void el.play().catch(() => undefined); else if (!on) el.pause(); SHOW_HOOK.mirror?.(sh.id, on, el.currentTime); return; }
      if (play) SHOW_HOOK.mirror?.(sh.id, true, 0);
      if (play) setBgAudio((l) => (l.some((x) => x.id === sh.id) ? l : [...l, sh]));
    };
    return () => { SHOW_HOOK.across = undefined; };
  }, []);
  useEffect(() => {
    if (ended) return;
    const t = setTimeout(() => cur.s.shapes.filter((sh) => sh.media?.start === 'auto').forEach((sh) => mediaApi('show', sh.id)?.play()), Math.round((cur.s.transition.type !== 'Không' ? cur.s.transition.dur : 0) * 1000) + 60);
    return () => clearTimeout(t);
  }, [pos, ended]); // eslint-disable-line react-hooks/exhaustive-deps

  const go = (p0: number, list = visible) => { const p = Math.max(0, Math.min(list.length - 1, p0)); setPos(p); const a = expand(list[p].s); setPlayed(autoFirst(a) ? 1 : 0); setEnded(false); setMStep(0); };
  /** tới trang thứ n (kể cả trang ẩn: chen vào đúng chỗ của nó) */
  const jump = (n: number) => { if (n < 0 || n >= slides.length) return; if (order && !visible.some((x) => x.i === n)) return; const list = visible.some((x) => x.i === n) ? visible : listOf(n); if (list !== visible) setExtra(n); go(list.findIndex((x) => x.i === n), list); };
  /* diễn tập: đo riêng từng trang; tạm dừng thì không tính, đếm lại chỉ xóa phần của trang đang chiếu */
  const spent = useRef<Record<number, number>>({}), [rehOff, setRehOff] = useState(false), [, tick] = useState(0), [askTime, setAskTime] = useState(false), keepTime = useRef<Record<number, number> | undefined>(undefined);
  const rehLive = !!rehearse && !rehOff && !ended && !askTime && !askInk;
  useEffect(() => {
    if (!rehLive) return; let t0 = performance.now(); const i = cur.i;
    const add = () => { const t = performance.now(); spent.current[i] = (spent.current[i] ?? 0) + (t - t0) / 1000; t0 = t; };
    const t = setInterval(() => { add(); tick((x) => x + 1); }, 200);
    return () => { clearInterval(t); add(); };
  }, [rehLive, cur.i]); // eslint-disable-line react-hooks/exhaustive-deps
  const hms = (s: number) => `${Math.floor(s / 3600)}:${String(Math.floor(s / 60) % 60).padStart(2, '0')}:${String(Math.floor(s) % 60).padStart(2, '0')}`;
  const total = () => Object.values(spent.current).reduce((a, b) => a + b, 0);
  const finish = (timed = false) => {
    if (rehearse && !timed) { setAskTime(true); return; }
    const has = Object.values(ink).some((x) => x.length);
    if (has) setAskInk(true);
    else onExit(cur.i, null, keepTime.current);
  };
  const doneTime = (save: boolean) => { keepTime.current = save ? Object.fromEntries(Object.entries(spent.current).map(([k, v]) => [k, Math.max(1, Math.round(v))])) : undefined; setAskTime(false); finish(true); };
  const next = () => {
    if (ended) return finish();
    if (played < tl.groups) setPlayed(played + 1);
    else if (mStep < seqMedia.length) { mediaApi('show', seqMedia[mStep].id)?.play(); setMStep(mStep + 1); }
    else if (pos < visible.length - 1) go(pos + 1);
    else if (setup.loop) go(0);
    else if (rehearse) finish();
    else setEnded(true);
  };
  /** bấm chuột: chạy tiếp hiệu ứng; sang trang chỉ khi trang bật chuyển Khi bấm chuột (phím mũi tên vẫn chuyển được) */
  const clickNext = () => { if (!ended && played >= tl.groups && mStep >= seqMedia.length && !cur.s.transition.onClick) return; next(); };
  /** lùi một bước: bỏ hiệu ứng vừa chạy; hết hiệu ứng thì về trang trước ở trạng thái đã chạy xong mọi hiệu ứng */
  const prev = () => {
    if (ended) return setEnded(false);
    const first = autoFirst(anims) ? 1 : 0;
    if (mStep > 0) { mediaApi('show', seqMedia[mStep - 1].id)?.pause(); setMStep(mStep - 1); }
    else if (played > first) setPlayed(played - 1);
    else if (pos > 0) { const p = pos - 1; const v = visible[p].s; setPos(p); setPlayed(timeline(expand(v)).groups); setMStep(v.shapes.filter((x) => x.media?.start === 'seq').length); }
  };

  useEffect(() => {
    const t = setInterval(() => setElapsed((e) => e + 1), 1000);
    const r = () => { setW(window.innerWidth); setH(window.innerHeight); };
    window.addEventListener('resize', r);
    return () => { clearInterval(t); window.removeEventListener('resize', r); };
  }, []);
  // Tự chuyển trang mà còn hiệu ứng Khi bấm: hết giờ thì lần lượt chạy nốt các hiệu ứng, xong mới sang trang (không bỏ sót nội dung)
  const autoAt = useRef({ pos: -1, t: 0 });
  // Tự chuyển trang theo thời gian đặt ở Chuyển tiếp (nếu thiết lập dùng thời gian)
  useEffect(() => {
    const a = cur.s.transition.after;
    if (rehearse || !setup.useTimings || a == null || ended || audience || paused || screen || grid) return;
    const now = Date.now(); if (autoAt.current.pos !== pos) autoAt.current = { pos, t: now };
    const run = played ? tl.groupLen[played - 1] ?? 0 : 0; // hiệu ứng của lần bấm vừa rồi còn đang chạy
    const wait = Math.max(run, autoAt.current.t + a * 1000 - now);
    const t = setTimeout(() => {
      if (played < tl.groups) return setPlayed(played + 1);
      if (pos < visible.length - 1) go(pos + 1); else if (setup.loop) { autoAt.current.pos = -1; go(0); } else setEnded(true);
    }, wait);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [pos, played, ended, setup.useTimings, setup.loop, cur.s.transition.after, paused, screen, grid]);
  const onKey = (e: ShowKey & { preventDefault?: () => void }) => {
      if (askInk || askTime) return;
      e.preventDefault?.();
      if (screen && ['b', '.', 'w', ','].includes(e.key.toLowerCase())) { setScreen(''); return; }
      if (screen) setScreen('');
      if (grid) { if (e.key === 'Escape' || e.key.toLowerCase() === 'g') setGrid(false); return; }
      if (/^\d$/.test(e.key)) { typed.current += e.key; return; }
      if (e.key !== 'Enter') typed.current = '';
      if (e.key === 'Enter' && typed.current) { const n = +typed.current - 1; typed.current = ''; jump(n); return; }
      if (e.ctrlKey && e.key.toLowerCase() === 'p') setTool('pen');
      else if (e.ctrlKey && e.key.toLowerCase() === 'i') setTool('hl');
      else if (e.ctrlKey && e.key.toLowerCase() === 'l') setTool('laser');
      else if (e.ctrlKey && e.key.toLowerCase() === 'e') setTool('eraser');
      else if (e.ctrlKey || e.altKey || e.metaKey) return;
      else if (['ArrowRight', 'ArrowDown', ' ', 'Enter', 'PageDown', 'n', 'N'].includes(e.key)) next();
      else if (['ArrowLeft', 'ArrowUp', 'Backspace', 'PageUp', 'p', 'P'].includes(e.key)) prev();
      else if (e.key === 'Home') go(0);
      else if (e.key === 'End') go(visible.length - 1);
      else if (e.key.toLowerCase() === 'b' || e.key === '.') setScreen('black');
      else if (e.key.toLowerCase() === 'w' || e.key === ',') setScreen('white');
      else if (e.key.toLowerCase() === 'g' || e.key === '-') setGrid(true);
      else if (e.key.toLowerCase() === 's' || e.key === '+') { setPaused(!paused); setHint(false); }
      else if (e.key.toLowerCase() === 'e') setInk((x) => ({ ...x, [cur.s.id]: [] }));
      else if (e.key === 'Escape') { if (tool !== 'none') setTool('none'); else finish(); }
  };
  useEffect(() => {
    const k = (e: KeyboardEvent) => {
      // cửa sổ khán giả: phím chuyển sang cửa sổ người thuyết trình xử lý
      if (audience) { e.preventDefault(); audience.send({ t: 'key', k: { key: e.key, ctrlKey: e.ctrlKey, altKey: e.altKey, metaKey: e.metaKey } }); return; }
      onKey(e);
    };
    window.addEventListener('keydown', k);
    return () => window.removeEventListener('keydown', k);
  });
  /* ---------- hai màn hình ---------- */
  const handlers = useRef({ onKey, next, st: null as ShowState | null, finish, follow: (_to: string) => undefined as void });
  handlers.current.onKey = onKey; handlers.current.next = clickNext; handlers.current.finish = finish;
  useEffect(() => {
    if (audience || rehearse || setup.mode === 'window' || localStorage.getItem('poffice.presenterView') === '0') return;
    const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
    const link = showLink(id); linkRef.current = { id, link };
    let alive = true;
    const off = link.on((m) => {
      if (m.t === 'hello') { link.send(inlineDeep({ t: 'deck' as const, slides, deck, setup, start, order })); if (handlers.current.st) link.send({ t: 'state', st: handlers.current.st }); }
      else if (m.t === 'key') handlers.current.onKey(m.k);
      else if (m.t === 'click') handlers.current.next();
      else if (m.t === 'link') handlers.current.follow(m.to);
      else if (m.t === 'end') handlers.current.finish();
    });
    void openAudience(id).then((ok) => { if (alive && ok) setDual({ id, link }); }); // một màn hình: vẫn giữ kênh để cắm màn hình thứ hai giữa chừng là dùng được
    return () => { alive = false; linkRef.current = null; off(); link.send({ t: 'end' }); closeAudience(id); setTimeout(() => link.close(), 300); };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    const st: ShowState = { pos, extra, played, mStep, screen, ended, ink, laser };
    handlers.current.st = st;
    dual?.link.send({ t: 'state', st });
  }, [dual, pos, extra, played, mStep, screen, ended, ink, laser]);
  useEffect(() => {
    if (!audience) return;
    return audience.on((m) => {
      if (m.t === 'media') {
        const bg = bgRefs.current.get(m.id), el = bg ?? mediaApi('show', m.id)?.el();
        if (!el) return; if (Math.abs(el.currentTime - m.at) > 0.6) el.currentTime = m.at;
        if (!m.play) el.pause(); else if (el.paused) { if (bg) void bg.play().catch(() => undefined); else mediaApi('show', m.id)?.play(); }
        return;
      }
      if (m.t !== 'state') return;
      const s = m.st;
      setExtra(s.extra); setPos(s.pos); setPlayed(s.played); setMStep(s.mStep); setScreen(s.screen); setEnded(s.ended); setInk(s.ink); setLaser(s.laser);
    });
  }, [audience]);
  // trình chiếu chiếm cả màn hình (không chỉ trong khung cửa sổ); chế độ đọc giữ cửa sổ
  useEffect(() => (audience || setup.mode === 'window' ? undefined : enterShowFullscreen()), []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { SHOW_HOOK.silent = !!dual; SHOW_HOOK.mirror = dual ? (id, play, at) => dual.link.send({ t: 'media', id, play, at }) : undefined; return () => { SHOW_HOOK.silent = false; SHOW_HOOK.mirror = undefined; }; }, [dual]);
  // rút/cắm màn hình thứ hai giữa lúc chiếu: cửa sổ khán giả đóng/mở theo, cửa sổ này đổi giữa chiếu một màn hình và chế độ người thuyết trình
  useEffect(() => {
    if (audience || rehearse || setup.mode === 'window' || localStorage.getItem('poffice.presenterView') === '0') return;
    const t = setInterval(() => { const l = linkRef.current; if (l) void syncAudience(l.id).then((on) => { if (on !== null && linkRef.current === l) setDual((d) => (on === !!d ? d : on ? l : null)); }); }, 2000);
    return () => clearInterval(t);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (!presenter) return; const t = setInterval(() => setClock(new Date()), 15000); return () => clearInterval(t); }, [presenter]);

  const SW = sizeOf(deck).w, SH = sizeOf(deck).h;
  /* Chế độ người thuyết trình vừa mọi cỡ cửa sổ (góp ý 30/12/2026: màn trong máy gập mất nửa phải của trang tiếp theo và ghi chú).
     Rộng hơn cao rõ rệt: trang đang chiếu bên trái, trang tiếp theo và ghi chú bên phải. Còn lại (điện thoại dựng dọc, màn trong máy gập):
     trang đang chiếu ở trên, phần dưới là trang tiếp theo và ghi chú, xếp cạnh nhau khi đủ rộng. Trang tiếp theo co theo cột, không cố định */
  const pvIn = presenter ? pvFrame(w, h) : null, pvStack = !!pvIn?.stack;
  const pvNext = pvIn ? Math.min(0.32, pvIn.sideW / SW, pvIn.nextH / SH) : 0.32;
  const scale = pvIn ? Math.max(0.1, Math.min(pvIn.mainW / SW, pvIn.mainH / SH)) : setup.mode === 'window' ? Math.min((w * 0.8) / SW, (h * 0.8) / SH) : Math.min(w / SW, h / SH);
  const mm = String(Math.floor(elapsed / 60)).padStart(2, '0') + ':' + String(elapsed % 60).padStart(2, '0');
  const tr = cur.s.transition;
  const trName = { 'Mờ dần': 'tr-fade', 'Đẩy': 'tr-push-' + tr.dir, 'Quét': 'tr-wipe-' + tr.dir, 'Tách': 'tr-split', 'Che': 'tr-cover-' + tr.dir, 'Hiện ra': 'tr-reveal', 'Thu phóng': 'tr-zoom' }[tr.type];
  const strokes = ink[cur.s.id] ?? [];

  const toSlide = (e: React.MouseEvent) => {
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
    return [Math.round((e.clientX - r.left) / scale), Math.round((e.clientY - r.top) / scale)] as [number, number];
  };
  const onDown = (e: React.MouseEvent) => {
    if (e.button !== 0) return;
    if (tool === 'pen' || tool === 'hl') {
      e.stopPropagation();
      drawing.current = { tool, color: tool === 'hl' && color === '#dc2626' ? '#facc15' : color, pts: [toSlide(e)] };
      setInk((x) => ({ ...x, [cur.s.id]: [...strokes, drawing.current!] }));
    } else if (tool === 'eraser') {
      e.stopPropagation();
      const [x, y] = toSlide(e);
      setInk((k) => ({ ...k, [cur.s.id]: strokes.filter((s) => !s.pts.some(([a, b]) => Math.hypot(a - x, b - y) < 14)) }));
    }
  };
  const onMove = (e: React.MouseEvent) => {
    if (tool === 'laser' || (e.ctrlKey && e.buttons === 1)) setLaser(toSlide(e));
    else if (laser) setLaser(null);
    if (drawing.current && e.buttons === 1) {
      drawing.current.pts.push(toSlide(e));
      setInk((x) => ({ ...x, [cur.s.id]: [...strokes.slice(0, -1), { ...drawing.current! }] }));
    }
  };
  const onUp = () => { drawing.current = null; };
  /* màn cảm ứng: vuốt ngang chuyển trang (trái = tiếp, phải = trước) khi không cầm bút; chạm vẫn là bước tiếp theo */
  const swipe = useRef<{ x: number; y: number } | null>(null);
  const onTouchStart = (e: React.TouchEvent) => { swipe.current = e.touches.length === 1 && tool === 'none' && !(e.target as HTMLElement).closest('.show-tools, .show-menu, .show-grid, .pv-side, video, audio, button') ? { x: e.touches[0].clientX, y: e.touches[0].clientY } : null; };
  const onTouchEnd = (e: React.TouchEvent) => {
    const a = swipe.current, t = e.changedTouches[0]; swipe.current = null; if (!a || !t || audience) return;
    const dx = t.clientX - a.x, dy = t.clientY - a.y;
    if (Math.abs(dx) < 40 || Math.abs(dx) < Math.abs(dy) * 1.5) return;
    if (dx < 0) { if (!ended) clickNext(); } else if (ended) setEnded(false); else prev();
  };
  /** đi theo liên kết của hình hoặc của chữ */
  const follow = (to: string) => {
    if (audience) { audience.send({ t: 'link', to }); return; }
    const h = to.startsWith('part:') ? `slide:${slides.findIndex((x) => x.part === to.slice(5)) + 1}` : to;
    if (/^(https?|mailto):/i.test(h)) openExternalUrl(h)
    else if (h === 'next') { if (pos < visible.length - 1) go(pos + 1)
    else if (setup.loop) go(0); else setEnded(true); }
    else if (h === 'prev') go(pos - 1)
    else if (h === 'first') go(0)
    else if (h === 'last') go(visible.length - 1)
    else if (h.startsWith('slide:')) jump(+h.slice(6) - 1);
  };
  handlers.current.follow = follow;
  const linkUnder = (e: React.MouseEvent) => (tool === 'none' ? (e.target as HTMLElement).closest?.('[data-href]')?.getAttribute('data-href') : null);
  const onClick = (e: React.MouseEvent) => { const to = linkUnder(e); if (to) return follow(to); if (audience) { audience.send({ t: 'click' }); return; } if (tool === 'none' && !laser) clickNext(); };

  const main = ended ? (
    <div className="show-end" style={{ width: SW * scale, height: SH * scale }} onClick={() => (audience ? audience.send({ t: 'click' }) : finish())}>Kết thúc trình chiếu. Bấm để thoát.</div>
  ) : (
    <div key={order ? pos : cur.s.id} className={'show-slide' + (tool !== 'none' ? ' tool-' + tool : '')} style={trName ? { animation: `${trName} ${tr.dur}s ease both` } : undefined}
      onMouseDown={onDown} onMouseMove={onMove} onMouseUp={onUp} onClick={onClick} onMouseLeave={() => setLaser(null)}>
      <SlideView s={cur.s} deck={deck} scale={scale} num={cur.i + 1} mediaShow onShapeClick={(sh) => follow(sh.href ?? '')} animOf={(t) => animStyle(tl.items, t, played, tl.groupLen)}
        overlay={<>
          <InkLayer strokes={strokes} />
          {laser && <i className="laser" style={{ left: laser[0], top: laser[1] }} />}
        </>} />
    </div>
  );
  const toolbar = (
    <div className={'show-tools' + (presenter ? ' pv-tools' : '')} onClick={(e) => e.stopPropagation()}>
      <button title="Trước" onClick={prev}><ChevronLeft size={16} /></button>
      <button title="Tiếp" onClick={next}><ChevronRight size={16} /></button>
      <span className="st-wrap">
        <button title="Bút và con trỏ laser" className={tool !== 'none' ? 'on' : ''} onClick={() => setMenu(menu === 'pen' ? '' : 'pen')}><Pen size={16} /></button>
        {menu === 'pen' && (
          <div className="show-menu">
            <button onClick={() => { setTool('laser'); setMenu(''); }}><Crosshair size={14} /> Con trỏ laser <small>Ctrl+L</small></button>
            <button onClick={() => { setTool('pen'); setMenu(''); }}><Pen size={14} /> Bút <small>Ctrl+P</small></button>
            <button onClick={() => { setTool('hl'); setMenu(''); }}><Highlighter size={14} /> Bút tô sáng <small>Ctrl+I</small></button>
            <button onClick={() => { setTool('eraser'); setMenu(''); }}><Eraser size={14} /> Tẩy <small>Ctrl+E</small></button>
            <button onClick={() => { setInk((x) => ({ ...x, [cur.s.id]: [] })); setMenu(''); }}><Trash2 size={14} /> Xóa mọi nét trên trang <small>E</small></button>
            <button onClick={() => { setTool('none'); setMenu(''); }}>Mũi tên (thôi vẽ) <small>Esc</small></button>
            <div className="show-colors">{PEN_COLORS.map((c) => <i key={c} title={c} style={{ background: c, outline: c === color ? '2px solid #fff' : undefined }} onClick={() => setColor(c)} />)}</div>
          </div>
        )}
      </span>
      <button title="Xem mọi trang chiếu (G)" onClick={() => setGrid(true)}><Grid3x3 size={16} /></button>
      <span className="st-wrap">
        <button title="Thêm" onClick={() => setMenu(menu === 'more' ? '' : 'more')}><MoreHorizontal size={16} /></button>
        {menu === 'more' && (
          <div className="show-menu">
            <button onClick={() => { setScreen('black'); setMenu(''); }}>Màn hình đen <small>B</small></button>
            <button onClick={() => { setScreen('white'); setMenu(''); }}>Màn hình trắng <small>W</small></button>
            <button onClick={() => { setMenu(''); finish(); }}>Kết thúc trình chiếu <small>Esc</small></button>
          </div>
        )}
      </span>
    </div>
  );
  const nextSlide = visible[pos + 1];
  return (
    <div className={'show' + (presenter ? ' presenter' : '') + (setup.mode === 'window' && !presenter ? ' windowed' : '')} onClick={() => setMenu('')} onTouchStart={onTouchStart} onTouchEnd={onTouchEnd}>
      {presenter ? (
        <div className={'pv' + (pvStack ? ' stack' : '') + (pvIn!.row ? ' row' : '') + (pvIn!.tight ? ' tight' : '')}>
          <div className="pv-main">
            <div className="pv-top"><Timer size={14} /> {mm} · Trang {cur.i + 1}/{slides.length} · Hiệu ứng {played}/{tl.groups}<span className="sp" />{dual && <span className="pv-dual" title="Khán giả đang xem trang chiếu trên màn hình thứ hai">Màn hình khán giả: đang chiếu</span>}<span className="pv-clock">{clock.toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' })}</span></div>
            <div className="pv-stage">{main}{screen && <div className={'pv-screen ' + screen} style={{ width: SW * scale, height: SH * scale }} onClick={(e) => { e.stopPropagation(); setScreen(''); }}>{screen === 'black' ? 'Khán giả đang thấy màn hình đen' : 'Khán giả đang thấy màn hình trắng'} · bấm để hiện lại</div>}</div>
            {toolbar}
          </div>
          <div className="pv-side">
            <div className="pv-next"><div className="muted">Tiếp theo</div>
            {played < tl.groups ? <div className="pv-end" style={{ width: SW * pvNext, height: SH * pvNext }}>Còn {tl.groups - played} hiệu ứng trên trang này</div> : nextSlide ? <SlideView s={nextSlide.s} deck={deck} scale={pvNext} num={nextSlide.i + 1} /> : <div className="pv-end" style={{ width: SW * pvNext, height: SH * pvNext }}>Kết thúc trình chiếu</div>}</div>
            <div className="pv-note">
            <div className="pv-nh"><span className="muted">Ghi chú</span><span className="sp" />
              <button title="Phóng to chữ ghi chú" onClick={(e) => { e.stopPropagation(); const v = Math.min(48, notesFs + 2); setNotesFs(v); localStorage.setItem('poffice.pvNotesFs', String(v)); }}>A<sup>+</sup></button>
              <button title="Thu nhỏ chữ ghi chú" onClick={(e) => { e.stopPropagation(); const v = Math.max(12, notesFs - 2); setNotesFs(v); localStorage.setItem('poffice.pvNotesFs', String(v)); }}>A<sup>−</sup></button></div>
            <div className="pv-notes" style={{ fontSize: notesFs }}>{raw(cur.s.notes) || '(Không có ghi chú)'}</div></div>
          </div>
        </div>
      ) : (
        <div className="show-center">{main}{!audience && toolbar}</div>
      )}
      {grid && (
        <div className="show-grid" onClick={(e) => e.stopPropagation()}>
          <div className="show-grid-h">Chọn trang chiếu để chuyển đến · Esc để quay lại</div>
          <div className="show-grid-list">
            {(order ? visible : slides.map((s, i) => ({ s, i }))).map((x, k) => (
              <div key={k} className={'sg-item' + ((order ? k === pos : x.i === cur.i) ? ' on' : '') + (x.s.hidden ? ' hid' : '')} title={x.s.hidden ? 'Trang chiếu đang ẩn' : undefined} onClick={() => { if (order) go(k); else jump(x.i); setGrid(false); }}>
                <SlideView s={x.s} deck={deck} scale={0.22} num={x.i + 1} />
                <span>{x.i + 1}{x.s.section ? ' · ' + x.s.section : ''}</span>
              </div>
            ))}
          </div>
        </div>
      )}
      {bgAudio.map((sh) => { const m = sh.media!; return (
        <audio key={sh.id} data-across={sh.id} autoPlay src={blobUrlOf(m.src)} muted={!!m.mute || !!dual}
          ref={(el) => { if (el) bgRefs.current.set(sh.id, el); else bgRefs.current.delete(sh.id); }}
          onEnded={(e) => { if (m.loop) { e.currentTarget.currentTime = m.trimSt ?? 0; void e.currentTarget.play().catch(() => undefined); } }}
          onLoadedMetadata={(e) => { e.currentTarget.volume = m.fadeIn ? 0 : Math.max(0, Math.min(1, m.vol / 100)); if (m.trimSt) e.currentTarget.currentTime = m.trimSt; }}
          onTimeUpdate={(e) => { const a = e.currentTarget; if (m.trimEnd && a.currentTime >= m.trimEnd) { if (m.loop) a.currentTime = m.trimSt ?? 0; else a.pause(); }
            // mờ dần vào/ra
            const st = m.trimSt ?? 0, en = m.trimEnd || a.duration; let f = 1; if (m.fadeIn) f = Math.min(f, (a.currentTime - st) / m.fadeIn); if (m.fadeOut && isFinite(en)) f = Math.min(f, (en - a.currentTime) / m.fadeOut); a.volume = Math.max(0, Math.min(1, (m.vol / 100) * f)); }} />
      ); })}
      {/* có màn hình khán giả hoặc chế độ người thuyết trình: chỉ che trang chiếu, ghi chú và đồng hồ vẫn thấy */}
      {screen && !presenter && <div className={'show-screen ' + screen} onClick={(e) => { e.stopPropagation(); setScreen(''); }} />}
      {rehearse && !askTime && !askInk && (
        <div className="reh-bar" role="toolbar" aria-label="Diễn tập" onClick={(e) => e.stopPropagation()} onTouchStart={(e) => e.stopPropagation()}>
          <b>Diễn tập</b>
          <button title="Tiếp" aria-label="Tiếp" onClick={next}><Play size={14} /></button>
          <button title={rehOff ? 'Đếm tiếp' : 'Tạm dừng đếm'} aria-label={rehOff ? 'Đếm tiếp' : 'Tạm dừng đếm'} className={rehOff ? 'on' : ''} onClick={() => setRehOff(!rehOff)}><Pause size={14} /></button>
          <span className="reh-t" title="Thời gian của trang này">{hms(spent.current[cur.i] ?? 0)}</span>
          <button title="Đếm lại trang này" aria-label="Đếm lại trang này" onClick={() => { spent.current[cur.i] = 0; tick((x) => x + 1); }}><RotateCcw size={14} /></button>
          <span className="reh-sum">Tổng {hms(total())}</span>
          <button title="Kết thúc diễn tập" aria-label="Kết thúc diễn tập" onClick={() => finish()}><X size={14} /></button>
        </div>
      )}
      {askTime && (
        <div className="show-ask" onClick={(e) => e.stopPropagation()}>
          <div className="dlg" role="dialog" aria-label="Lưu thời gian diễn tập" style={{ width: 420 }}>
            <div className="dlg-head">Lưu thời gian diễn tập</div>
            <div className="dlg-body"><p>Tổng thời gian trình chiếu là <b>{hms(total())}</b>. Lưu thời gian của từng trang để dùng khi trình chiếu?</p>
              <p className="muted small">Thời gian từng trang hiện dưới hình thu nhỏ ở Sắp xếp trang, sửa lại được ở thẻ Chuyển tiếp.</p></div>
            <div className="dlg-foot"><button className="btn primary" autoFocus onClick={() => doneTime(true)}>Lưu</button><button className="btn" onClick={() => doneTime(false)}>Không lưu</button></div>
          </div>
        </div>
      )}
      {askInk && (
        <div className="show-ask" onClick={(e) => e.stopPropagation()}>
          <div className="dlg" style={{ width: 380 }}>
            <div className="dlg-head">P.Office Slide</div>
            <div className="dlg-body">Bạn có muốn giữ các chú thích bằng bút trên trang chiếu không?</div>
            <div className="dlg-foot">
              <button className="btn primary" onClick={() => onExit(cur.i, ink, keepTime.current)}>Giữ</button>
              <button className="btn" onClick={() => onExit(cur.i, null, keepTime.current)}>Bỏ</button>
            </div>
          </div>
        </div>
      )}
      {paused && !audience && cur.s.transition.after != null && setup.useTimings && <div className="show-paused">Đã dừng tự chuyển trang · S để tiếp tục</div>}
      {hint && !presenter && !ended && !audience && <div className="show-hint">{document.documentElement.dataset.ff !== 'desktop' && document.documentElement.dataset.ff ? 'Vuốt trái, phải để chuyển trang · chạm để sang bước tiếp' : '← → chuyển · G lưới trang · Ctrl+P bút · Ctrl+L laser · B/W màn hình · S dừng tự chuyển · số + Enter · Esc thoát'}</div>}
    </div>
  );
}

/** Cửa sổ khán giả (#__show:<mã>): xin bản trình bày từ cửa sổ người thuyết trình rồi chiếu toàn màn hình theo trạng thái nhận được. */
export function AudienceShow({ id }: { id: string }) {
  const link = useMemo(() => showLink(id), [id]);
  const [data, setData] = useState<{ slides: SlideT[]; deck: Deck; setup: ShowSetup; start: number; order?: number[] } | null>(null);
  useEffect(() => {
    const off = link.on((m) => {
      if (m.t === 'deck') setData({ slides: m.slides, deck: m.deck, setup: { ...m.setup, mode: 'full' }, start: m.start, order: m.order });
      else if (m.t === 'end') { window.close(); setData(null); }
    });
    link.send({ t: 'hello' });
    const again = setInterval(() => { if (!document.querySelector('.show')) link.send({ t: 'hello' }); }, 700);
    return () => { off(); clearInterval(again); };
  }, [link]);
  if (!data) return <div className="show audience-wait" />;
  return <SlideShow slides={data.slides} deck={data.deck} start={data.start} presenter={false} setup={data.setup} audience={link} order={data.order} onExit={() => link.send({ t: 'end' })} />;
}
