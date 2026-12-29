/* L11 (P2): Video và âm thanh trên trang chiếu như PowerPoint cho Windows – phần giao diện:
   đọc tệp (ảnh bìa = khung đầu, thời lượng), biểu tượng loa, phát/tạm dừng/tua có cắt và mờ dần, thanh điều khiển dưới hình
   đang chọn, phát trong trình chiếu (Tự động / Theo trình tự bấm / Khi bấm vào, toàn màn hình, ẩn khi không phát, lặp, tua lại),
   hộp thoại Cắt video/âm thanh. */
import { raw } from '../../i18n/raw';
import { useEffect, useRef, useState, type CSSProperties } from 'react';
import { Pause, Play, Volume2, VolumeX } from 'lucide-react';
import { Dialog, notify } from '../../shell/ui';
import type { Media, Shape } from './model';
import { MEDIA_MIME, fmtTime, newMedia, parseSec } from './media';

/* ---------- tệp ---------- */
const blobUrls = new Map<string, string>();
/** data URL → blob URL (phát và tua nhanh hơn; dùng chung cho mọi lần vẽ) */
export function blobUrlOf(src: string): string {
  if (!src.startsWith('data:')) return src;
  let u = blobUrls.get(src);
  if (!u) {
    const i = src.indexOf(','), head = src.slice(5, i), mime = head.split(';')[0] || 'application/octet-stream';
    const bin = atob(src.slice(i + 1)); const bytes = new Uint8Array(bin.length);
    for (let k = 0; k < bin.length; k++) bytes[k] = bin.charCodeAt(k);
    u = URL.createObjectURL(new Blob([bytes], { type: mime })); blobUrls.set(src, u);
  }
  return u;
}
const readDataUrl = (f: Blob) => new Promise<string>((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result)); r.onerror = () => rej(r.error); r.readAsDataURL(f); });
let iconCache = '';
/** biểu tượng loa (ảnh bìa của âm thanh, như PowerPoint) */
export function audioIcon(): string {
  if (iconCache) return iconCache;
  const cv = document.createElement('canvas'); cv.width = cv.height = 96;
  const g = cv.getContext('2d');
  if (!g) return (iconCache = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==');
  g.fillStyle = '#9D174D'; g.strokeStyle = '#9D174D'; g.lineWidth = 6; g.lineCap = 'round';
  g.beginPath(); g.moveTo(14, 36); g.lineTo(32, 36); g.lineTo(54, 16); g.lineTo(54, 80); g.lineTo(32, 60); g.lineTo(14, 60); g.closePath(); g.fill();
  g.beginPath(); g.arc(56, 48, 14, -0.9, 0.9); g.stroke();
  g.beginPath(); g.arc(56, 48, 26, -0.9, 0.9); g.stroke();
  return (iconCache = cv.toDataURL('image/png'));
}
/** chụp khung hiện tại của video thành PNG */
export function frameOf(v: HTMLVideoElement): string | null {
  if (!v.videoWidth) return null;
  const cv = document.createElement('canvas'); cv.width = v.videoWidth; cv.height = v.videoHeight;
  const g = cv.getContext('2d'); if (!g) return null;
  try { g.drawImage(v, 0, 0); return cv.toDataURL('image/png'); } catch { return null; }
}
/** khung ở thời điểm t (giây) của tệp video */
export function frameAt(src: string, t: number): Promise<{ poster: string | null; w: number; h: number; dur: number }> {
  return new Promise((res) => {
    const v = document.createElement('video'); v.muted = true; v.preload = 'auto'; v.playsInline = true;
    let done = false;
    const fin = (poster: string | null) => { if (done) return; done = true; res({ poster, w: v.videoWidth || 640, h: v.videoHeight || 360, dur: isFinite(v.duration) ? v.duration : 0 }); v.removeAttribute('src'); v.load(); };
    v.onloadeddata = () => { const d = isFinite(v.duration) ? v.duration : 0; const at = Math.min(Math.max(0, t), Math.max(0, d - 0.05)); if (at > 0.001) v.currentTime = at; else fin(frameOf(v)); };
    v.onseeked = () => fin(frameOf(v));
    v.onerror = () => fin(null);
    setTimeout(() => fin(frameOf(v)), 6000);
    v.src = blobUrlOf(src);
  });
}
const durationOf = (src: string) => new Promise<number>((res) => {
  const a = document.createElement('audio'); a.preload = 'metadata';
  a.onloadedmetadata = () => res(isFinite(a.duration) ? a.duration : 0); a.onerror = () => res(0);
  setTimeout(() => res(0), 5000); a.src = blobUrlOf(src);
});
/** đọc tệp chèn vào: kiểu, data URL, ảnh bìa (khung đầu của video / biểu tượng loa), kích thước, thời lượng */
export async function probeMedia(f: File, type: Media['type']): Promise<{ media: Media; poster: string; w: number; h: number }> {
  const ext = f.name.split('.').pop()?.toLowerCase() ?? '';
  const mime = f.type || MEDIA_MIME[ext] || (type === 'video' ? 'video/mp4' : 'audio/mpeg');
  const src = await readDataUrl(new Blob([await f.arrayBuffer()], { type: mime }));
  if (type === 'audio') { const dur = await durationOf(src); return { media: newMedia('audio', src, mime, f.name, dur), poster: audioIcon(), w: 48, h: 48 }; }
  const fr = await frameAt(src, 0);
  return { media: newMedia('video', src, mime, f.name, fr.dur), poster: fr.poster ?? blankPoster(fr.w, fr.h), w: fr.w, h: fr.h };
}
function blankPoster(w: number, h: number): string {
  const cv = document.createElement('canvas'); cv.width = Math.max(16, Math.min(640, w)); cv.height = Math.max(9, Math.round(cv.width * h / Math.max(1, w)));
  const g = cv.getContext('2d'); if (g) { g.fillStyle = '#111827'; g.fillRect(0, 0, cv.width, cv.height); g.fillStyle = '#fff'; g.beginPath(); const cx = cv.width / 2, cy = cv.height / 2, r = Math.min(cv.width, cv.height) / 6; g.moveTo(cx - r * 0.6, cy - r); g.lineTo(cx + r, cy); g.lineTo(cx - r * 0.6, cy + r); g.closePath(); g.fill(); }
  return cv.toDataURL('image/png');
}

/** như PowerPoint “Không thể phát phương tiện”: bộ giải mã của máy không đọc được định dạng (tệp vẫn được giữ nguyên khi lưu) */
let lastWarn = 0;
export function cannotPlay(m: Media, name?: string) {
  if (Date.now() - lastWarn < 3000) return; lastWarn = Date.now();
  notify(`Không phát được ${m.type === 'video' ? 'video' : 'âm thanh'} “${m.file ?? name ?? ''}” trên máy này (định dạng ${m.mime}). Tệp vẫn được giữ nguyên trong bài trình bày; nên dùng ${m.type === 'video' ? 'MP4 (H.264/AAC)' : 'MP3 hoặc M4A'}.`);
}

/* ---------- điều khiển phát ---------- */
export type MediaApi = { play: () => void; pause: () => void; toggle: () => void; playing: () => boolean; el: () => HTMLMediaElement | null };
const REG = new Map<string, MediaApi>();
/** phương tiện đang hiện: scope 'edit' (cửa sổ soạn) hoặc 'show' (trình chiếu) */
export const mediaApi = (scope: 'edit' | 'show', id: string) => REG.get(scope + ':' + id);
const ping = () => window.dispatchEvent(new Event('po-media'));
/** âm thanh Phát qua các trang chiếu: trình chiếu giữ phần tử riêng không theo trang */
/** silent: cửa sổ người thuyết trình khi có màn hình khán giả – không phát tiếng hai lần */
/** play: true phát, false dừng, 'toggle' đảo; mirror: báo cửa sổ khán giả phát/dừng theo */
export const SHOW_HOOK: { across?: (sh: Shape, play: boolean | 'toggle') => void; silent?: boolean; mirror?: (id: string, play: boolean, at: number) => void } = {};

export function MediaEl(p: { sh: Shape; scope: 'edit' | 'show'; selected?: boolean; scale: number; slide: { w: number; h: number } }) {
  const { sh } = p; const m = sh.media!;
  const ref = useRef<HTMLVideoElement>(null);
  const [playing, setPlaying] = useState(false);
  const [t, setT] = useState(m.trimSt ?? 0);
  const [fresh, setFresh] = useState(true);
  const [muted, setMuted] = useState(false);
  const url = blobUrlOf(m.src);
  const st = m.trimSt ?? 0;
  const endOf = (el: HTMLMediaElement) => { const d = isFinite(el.duration) ? el.duration : m.dur ?? 0; return m.trimEnd && m.trimEnd > st ? Math.min(m.trimEnd, d || m.trimEnd) : d; };
  const across = p.scope === 'show' && m.type === 'audio' && !!m.across;
  const finish = (el: HTMLMediaElement) => {
    el.pause(); setPlaying(false); ping();
    if (m.rewind) { el.currentTime = st; setT(st); setFresh(true); }
  };
  const api = useRef<MediaApi>({} as MediaApi);
  api.current.el = () => ref.current;
  api.current.playing = () => !!ref.current && !ref.current.paused;
  api.current.play = () => {
    if (across) { SHOW_HOOK.across?.(sh, true); return; }
    const el = ref.current; if (!el) return;
    const en = endOf(el);
    if (el.currentTime < st - 0.01 || (en && el.currentTime >= en - 0.05) || el.ended) el.currentTime = st;
    el.volume = Math.max(0, Math.min(1, m.vol / 100)); el.muted = !!m.mute || muted || !!SHOW_HOOK.silent;
    void el.play().catch((e: unknown) => { if ((e as { name?: string })?.name === 'NotSupportedError' || el.error) cannotPlay(m, sh.name); });
  };
  api.current.pause = () => { if (across) { SHOW_HOOK.across?.(sh, false); return; } ref.current?.pause(); };
  api.current.toggle = () => { if (across) { SHOW_HOOK.across?.(sh, 'toggle'); return; } if (ref.current && !ref.current.paused) api.current.pause(); else api.current.play(); };
  useEffect(() => {
    const key = p.scope + ':' + sh.id; const a = api.current; REG.set(key, a);
    const el = ref.current;
    return () => { if (REG.get(key) === a) REG.delete(key); el?.pause(); };
  }, [p.scope, sh.id]);
  // vòng vẽ khi đang phát: cắt (dừng ở điểm kết thúc), mờ dần vào/ra (âm lượng; video mờ cả hình)
  useEffect(() => {
    if (!playing) return;
    let raf = 0;
    const tick = () => {
      const el = ref.current; if (!el) return;
      const ct = el.currentTime, en = endOf(el);
      if (m.trimEnd && en && ct >= en) { if (m.loop) el.currentTime = st; else { finish(el); return; } }
      let f = 1;
      if (m.fadeIn) f = Math.min(f, Math.max(0, (ct - st) / m.fadeIn));
      if (m.fadeOut && en) f = Math.min(f, Math.max(0, (en - ct) / m.fadeOut));
      el.volume = Math.max(0, Math.min(1, (m.vol / 100) * f));
      if (m.type === 'video') el.style.opacity = String(m.fadeIn || m.fadeOut ? Math.max(0.02, f) : 1);
      setT(ct);
      raf = requestAnimationFrame(tick);
    };
    raf = requestAnimationFrame(tick);
    return () => cancelAnimationFrame(raf);
  }, [playing, m.trimEnd, m.trimSt, m.fadeIn, m.fadeOut, m.vol, m.loop]); // eslint-disable-line react-hooks/exhaustive-deps
  const events = {
    onPlay: () => { setPlaying(true); setFresh(false); ping(); if (p.scope === 'show') SHOW_HOOK.mirror?.(sh.id, true, ref.current?.currentTime ?? 0); },
    onPause: () => { setPlaying(false); ping(); if (p.scope === 'show') SHOW_HOOK.mirror?.(sh.id, false, ref.current?.currentTime ?? 0); },
    onEnded: (e: React.SyntheticEvent<HTMLMediaElement>) => finish(e.currentTarget),
    onTimeUpdate: (e: React.SyntheticEvent<HTMLMediaElement>) => setT(e.currentTarget.currentTime),
    onLoadedMetadata: (e: React.SyntheticEvent<HTMLMediaElement>) => { if (st > 0) e.currentTarget.currentTime = st; },
  };
  const loopNative = !!m.loop && !m.trimEnd;
  const el = m.type === 'video'
    ? <video ref={ref} className="media-v" src={url} preload="metadata" playsInline loop={loopNative} {...events} />
    : <audio ref={ref as unknown as React.RefObject<HTMLAudioElement>} src={url} preload="metadata" loop={loopNative} {...events} />;
  const bar = (cls: string) => {
    const en = ref.current ? endOf(ref.current) : (m.trimEnd ?? m.dur ?? 0);
    const len = Math.max(0.001, en - st), frac = Math.max(0, Math.min(1, (t - st) / len));
    const w = Math.max(240, sh.w * p.scale);
    return (
      <div className={'media-bar ' + cls} style={{ width: w, transform: `scale(${1 / p.scale})` }} onMouseDown={(e) => e.stopPropagation()} onClick={(e) => e.stopPropagation()}>
        <button className="mb-play" aria-label={playing ? 'Tạm dừng' : 'Phát'} title={playing ? 'Tạm dừng (Alt+P)' : 'Phát (Alt+P)'} onClick={() => api.current.toggle()}>{playing ? <Pause size={14} /> : <Play size={14} />}</button>
        <div className="mb-track" role="slider" aria-label="Vị trí phát" aria-valuenow={Math.round(t * 100) / 100}
          onMouseDown={(e) => { const r = e.currentTarget.getBoundingClientRect(); const x = (e.clientX - r.left) / r.width; const v = ref.current; if (v) { v.currentTime = st + Math.max(0, Math.min(1, x)) * len; setT(v.currentTime); setFresh(false); } }}>
          <i style={{ width: `${frac * 100}%` }} />
        </div>
        <span className="mb-time">{fmtTime(Math.max(0, t - st))}</span>
        <button className="mb-vol" aria-label={muted ? 'Bật tiếng' : 'Tắt tiếng'} title={muted ? 'Bật tiếng' : 'Tắt tiếng'} onClick={() => { const v = !muted; setMuted(v); if (ref.current) ref.current.muted = v || !!m.mute; }}>{muted || m.mute ? <VolumeX size={14} /> : <Volume2 size={14} />}</button>
      </div>
    );
  };
  if (p.scope === 'edit') {
    const showVideo = m.type === 'video' && (playing || !fresh);
    return (
      <>
        <div className="media-ov" style={{ visibility: showVideo ? 'visible' : 'hidden' }}>{el}</div>
        {p.selected && bar('edit')}
      </>
    );
  }
  // trình chiếu
  const hidden = !!m.hide && (m.type === 'audio' || !playing);
  const full = m.type === 'video' && !!m.full && playing;
  const box: CSSProperties = full ? { position: 'absolute', left: -sh.x, top: -sh.y, width: p.slide.w, height: p.slide.h, background: '#000', zIndex: 40 } : { position: 'absolute', inset: 0 };
  return (
    <div className={'media-show' + (playing ? ' playing' : '')} data-media={sh.id} style={{ ...box, visibility: hidden ? 'hidden' : 'visible' }}
      onMouseDown={(e) => e.stopPropagation()} onClick={(e) => { e.stopPropagation(); api.current.toggle(); }}>
      {m.type === 'video' ? (
        <>
          <video ref={ref} className="media-v" src={url} preload="auto" playsInline loop={loopNative} style={{ objectFit: full ? 'contain' : 'fill' }} {...events} />
          {fresh && !playing && sh.src && <img className="media-poster" src={sh.src} alt="" />}
        </>
      ) : <>{sh.src && <img className="media-poster" src={sh.src} alt="" />}{!across && el}</>}
      {!hidden && bar('show')}
    </div>
  );
}

/* ---------- Cắt video/âm thanh ---------- */
export function TrimDialog(p: { sh: Shape; onClose: () => void; onOk: (st: number | undefined, en: number | undefined) => void }) {
  const m = p.sh.media!;
  const ref = useRef<HTMLVideoElement>(null);
  const [dur, setDur] = useState(m.dur ?? 0);
  const [st, setSt] = useState(m.trimSt ?? 0);
  const [en, setEn] = useState(m.trimEnd ?? m.dur ?? 0);
  const [stTxt, setStTxt] = useState(fmtSec(m.trimSt ?? 0));
  const [enTxt, setEnTxt] = useState(fmtSec(m.trimEnd ?? m.dur ?? 0));
  // người dùng đã nhập/kéo điểm kết thúc: siêu dữ liệu tải muộn (máy chậm) không được ghi đè lên số vừa nhập
  const enTouched = useRef(false);
  const [t, setT] = useState(m.trimSt ?? 0);
  const [err, setErr] = useState('');
  const url = blobUrlOf(m.src);
  useEffect(() => {
    if (!ref.current) return;
    const v = ref.current; const tick = () => { setT(v.currentTime); if (!v.paused && v.currentTime >= en) v.pause(); };
    v.addEventListener('timeupdate', tick); return () => v.removeEventListener('timeupdate', tick);
  }, [en]);
  const setStart = (v: number) => { const x = Math.max(0, Math.min(v, en - 0.1)); setSt(x); setStTxt(fmtSec(x)); if (ref.current) ref.current.currentTime = x; };
  const setEnd = (v: number) => { const x = Math.min(dur || v, Math.max(v, st + 0.1)); setEn(x); setEnTxt(fmtSec(x)); if (ref.current) ref.current.currentTime = Math.max(st, x - 0.05); };
  const ok = () => {
    const a = parseSec(stTxt), b = parseSec(enTxt);
    if (a === null || b === null || b <= a || (dur && b > dur + 0.01)) { setErr(`Thời điểm không hợp lệ: bắt đầu phải nhỏ hơn kết thúc và không quá ${fmtSec(dur)} giây.`); return; }
    p.onOk(a > 0.001 ? a : undefined, dur && b >= dur - 0.01 ? undefined : b);
  };
  const isVideo = m.type === 'video';
  return (
    <Dialog title={isVideo ? 'Cắt video' : 'Cắt âm thanh'} onClose={p.onClose} width={520}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="trim-wrap">
        <div className="muted small">{raw(m.file) ?? raw(p.sh.name) ?? ''} · Thời lượng: {fmtSec(Math.max(0, en - st))} giây</div>
        {isVideo
          ? <video ref={ref} className="trim-v" src={url} preload="auto" playsInline onLoadedMetadata={(e) => { const d = e.currentTarget.duration; if (isFinite(d)) { setDur(d); if (!m.trimEnd && !enTouched.current) { setEn(d); setEnTxt(fmtSec(d)); } } e.currentTarget.currentTime = st; }} />
          : <audio ref={ref as unknown as React.RefObject<HTMLAudioElement>} src={url} preload="auto" onLoadedMetadata={(e) => { const d = e.currentTarget.duration; if (isFinite(d)) { setDur(d); if (!m.trimEnd && !enTouched.current) { setEn(d); setEnTxt(fmtSec(d)); } } }} />}
        <div className="trim-track" aria-label="Dải cắt">
          <i className="trim-sel" style={{ left: `${dur ? (st / dur) * 100 : 0}%`, width: `${dur ? ((en - st) / dur) * 100 : 100}%` }} />
          <i className="trim-cur" style={{ left: `${dur ? (t / dur) * 100 : 0}%` }} />
        </div>
        <div className="trim-row">
          <label>Thời điểm bắt đầu <input aria-label="Thời điểm bắt đầu" value={stTxt} onChange={(e) => setStTxt(e.target.value)} onBlur={() => { const v = parseSec(stTxt); if (v !== null) setStart(v); }} /></label>
          <input type="range" aria-label="Kéo điểm bắt đầu" min={0} max={dur || 1} step={0.01} value={st} onChange={(e) => setStart(+e.target.value)} />
        </div>
        <div className="trim-row">
          <label>Thời điểm kết thúc <input aria-label="Thời điểm kết thúc" value={enTxt} onChange={(e) => { enTouched.current = true; setEnTxt(e.target.value); }} onBlur={() => { const v = parseSec(enTxt); if (v !== null) setEnd(v); }} /></label>
          <input type="range" aria-label="Kéo điểm kết thúc" min={0} max={dur || 1} step={0.01} value={en} onChange={(e) => { enTouched.current = true; setEnd(+e.target.value); }} />
        </div>
        <div className="trim-row"><button className="btn" onClick={() => { const v = ref.current; if (!v) return; if (!v.paused) v.pause(); else { if (v.currentTime < st || v.currentTime >= en - 0.05) v.currentTime = st; void v.play().catch(() => undefined); } }}><Play size={14} /> Phát thử đoạn đã cắt</button><span className="muted small">{fmtTime(t)}</span></div>
        {err && <div role="alert" className="err small">{err}</div>}
      </div>
    </Dialog>
  );
}
const fmtSec = (v: number) => (Math.round(v * 100) / 100).toFixed(2).replace('.', ',');
