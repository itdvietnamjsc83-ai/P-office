/* L11 (P2): Video và âm thanh trên trang chiếu như PowerPoint cho Windows – phần không phụ thuộc trình duyệt:
   định dạng tệp, dấu vân tay, ghi/đọc thời gian phát trong p:timing (p:video/p:audio + cMediaNode, hiệu ứng mediacall
   playFrom trong chuỗi chính, chuỗi kích hoạt togglePause khi bấm vào hình) và phần p14:media (cắt, mờ dần). */
import type { Media, MediaStart, Shape } from './model';

export const MEDIA_MIME: Record<string, string> = {
  mp4: 'video/mp4', m4v: 'video/mp4', mov: 'video/quicktime', webm: 'video/webm', ogv: 'video/ogg', wmv: 'video/x-ms-wmv', avi: 'video/x-msvideo', mpg: 'video/mpeg', mpeg: 'video/mpeg', mkv: 'video/x-matroska',
  mp3: 'audio/mpeg', m4a: 'audio/mp4', wav: 'audio/wav', ogg: 'audio/ogg', oga: 'audio/ogg', wma: 'audio/x-ms-wma', aac: 'audio/aac', aif: 'audio/x-aiff', aiff: 'audio/x-aiff', flac: 'audio/flac',
};
/** đuôi tệp ghi vào ppt/media theo kiểu MIME (ưu tiên đuôi tên tệp gốc) */
export function mediaExt(m: Pick<Media, 'mime' | 'file' | 'type'>): string {
  const fe = m.file?.split('.').pop()?.toLowerCase();
  const mm = normMime(m.mime);
  if (fe && MEDIA_MIME[fe] && MEDIA_MIME[fe] === mm) return fe;
  const hit = Object.entries(MEDIA_MIME).find(([, v]) => v === mm);
  return hit ? hit[0] : m.type === 'audio' ? 'mp3' : 'mp4';
}
export const REL_VIDEO = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/video';
export const REL_AUDIO = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio';
export const REL_MEDIA = 'http://schemas.microsoft.com/office/2007/relationships/media';
export const P14_MEDIA_URI = '{DAA4B4D4-6D71-4841-9C94-3DE2FC9F2A24}';

/** Âm lượng như PowerPoint: Thấp / Trung bình / Cao / Tắt tiếng */
export const VOL_LEVELS: [string, number][] = [['Thấp', 25], ['Trung bình', 50], ['Cao', 100]];
export const volLabel = (m: Pick<Media, 'vol' | 'mute'>) => (m.mute ? 'Tắt tiếng' : m.vol < 38 ? 'Thấp' : m.vol < 70 ? 'Trung bình' : 'Cao');
export const START_LABEL: Record<MediaStart, string> = { seq: 'Theo trình tự bấm', auto: 'Tự động', click: 'Khi bấm vào' };

/** Kiểu MIME chuẩn theo đuôi tệp – mỗi trình duyệt gọi khác nhau (WebKit/macOS: audio/x-wav, audio/wave, audio/mp3…),
    lệch thì Lưu phương tiện ra sai đuôi (tone.wav thành tone.mp3) và PPTX ghi sai kiểu nội dung */
export const normMime = (mime: string, file?: string): string => {
  const fe = file?.split('.').pop()?.toLowerCase();
  if (fe && MEDIA_MIME[fe]) return MEDIA_MIME[fe];
  const alias: Record<string, string> = { 'audio/x-wav': 'audio/wav', 'audio/wave': 'audio/wav', 'audio/vnd.wave': 'audio/wav', 'audio/mp3': 'audio/mpeg', 'audio/x-mpeg': 'audio/mpeg', 'audio/x-m4a': 'audio/mp4', 'audio/m4a': 'audio/mp4', 'audio/aiff': 'audio/x-aiff', 'video/x-m4v': 'video/mp4' };
  return alias[mime] ?? mime;
};
export const newMedia = (type: Media['type'], src: string, mime: string, file?: string, dur?: number): Media => ({ type, src, mime: normMime(mime, file), file, start: 'seq', vol: 100, ...(dur ? { dur } : {}) });

/** dấu vân tay phần phương tiện nằm trong XML hình: tệp, cắt, mờ dần, ảnh bìa */
export const mediaPartPrint = (m: Media, poster?: string) =>
  JSON.stringify([m.type, m.src.length, m.src.slice(-48), m.trimSt ?? 0, m.trimEnd ?? 0, m.fadeIn ?? 0, m.fadeOut ?? 0, poster?.length ?? 0, poster?.slice(-32) ?? '']);
/** dấu vân tay tùy chọn phát (phần nằm trong p:timing) của cả trang */
export const mediaTimingSig = (shapes: Shape[]) =>
  JSON.stringify(shapes.filter((s) => s.media).map((s) => { const m = s.media!; return [s.id, m.start, m.vol, !!m.mute, !!m.loop, !!m.rewind, !!m.full, !!m.hide, !!m.across]; }));

/** thời điểm (giây) → "mm:ss,cc" như thanh điều khiển của PowerPoint */
export const fmtTime = (t: number) => {
  const v = Math.max(0, t || 0), mm = Math.floor(v / 60), ss = Math.floor(v % 60), cc = Math.floor((v * 100) % 100);
  return `${String(mm).padStart(2, '0')}:${String(ss).padStart(2, '0')},${String(cc).padStart(2, '0')}`;
};
/** đọc số giây người dùng gõ: "1,5", "1.5", "00:01,50" */
export const parseSec = (s: string): number | null => {
  const t = s.trim().replace(',', '.'); if (!t) return 0;
  const m = /^(?:(\d+):)?(\d+(?:\.\d+)?)$/.exec(t); if (!m) return null;
  return (m[1] ? +m[1] * 60 : 0) + +m[2];
};
const ms = (sec: number) => String(Math.round(sec * 1000 * 100) / 100);

/** p14:media (r:embed) kèm cắt và mờ dần */
export function p14MediaXml(m: Media, embedRid: string): string {
  const st = m.trimSt ?? 0, en = m.trimEnd ?? 0;
  const trim = st > 0 || en > 0 ? `<p14:trim${st > 0 ? ` st="${ms(st)}"` : ''}${en > 0 ? ` end="${ms(en)}"` : ''}/>` : '';
  const fade = (m.fadeIn ?? 0) > 0 || (m.fadeOut ?? 0) > 0 ? `<p14:fade${m.fadeIn ? ` inDur="${ms(m.fadeIn)}"` : ''}${m.fadeOut ? ` outDur="${ms(m.fadeOut)}"` : ''}/>` : '';
  return `<p:extLst><p:ext uri="${P14_MEDIA_URI}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="${embedRid}">${trim}${fade}</p14:media></p:ext></p:extLst>`;
}
/** đọc p14:trim / p14:fade (mili giây) → giây */
export function readP14(media: Element | undefined): Pick<Media, 'trimSt' | 'trimEnd' | 'fadeIn' | 'fadeOut'> {
  if (!media) return {};
  const k = (n: string) => Array.from(media.children).find((c) => c.localName === n);
  const num = (e: Element | undefined, a: string) => { const v = e?.getAttribute(a); return v ? Math.round(parseFloat(v)) / 1000 : undefined; };
  const o: Pick<Media, 'trimSt' | 'trimEnd' | 'fadeIn' | 'fadeOut'> = {};
  const tr = k('trim'), fd = k('fade');
  const st = num(tr, 'st'), en = num(tr, 'end'), fi = num(fd, 'inDur'), fo = num(fd, 'outDur');
  if (st) o.trimSt = st; if (en) o.trimEnd = en; if (fi) o.fadeIn = fi; if (fo) o.fadeOut = fo;
  return o;
}

/* ---------- thời gian phát (p:timing) ---------- */
type IdRef = { n: number };
/** hiệu ứng mediacall playFrom (Phát) trong chuỗi chính */
export const playFromXml = (spid: number, node: 'clickEffect' | 'afterEffect' | 'withEffect', dur: number, id: IdRef) =>
  `<p:par><p:cTn id="${++id.n}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="${node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="${++id.n}" dur="${Math.max(1, Math.round(dur * 1000))}" fill="hold"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>`;
/** chuỗi kích hoạt: bấm vào hình → Phát/Tạm dừng (togglePause) */
export const toggleSeqXml = (spid: number, id: IdRef) =>
  `<p:seq concurrent="1" nextAc="seek"><p:cTn id="${++id.n}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cond></p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst><p:par><p:cTn id="${++id.n}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${++id.n}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${++id.n}" presetID="2" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="togglePause"><p:cBhvr><p:cTn id="${++id.n}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`;
/** nút phương tiện: âm lượng, tắt tiếng, phát qua các trang, ẩn khi không phát, lặp, tua lại */
export function mediaNodeXml(m: Media, spid: number, id: IdRef): string {
  const tag = m.type === 'video' ? 'video' : 'audio';
  const attrs = `vol="${Math.round(Math.max(0, Math.min(100, m.vol)) * 1000)}"${m.mute ? ' mute="1"' : ''}${m.type === 'audio' && m.across ? ' numSld="999"' : ''}${m.hide ? ' showWhenStopped="0"' : ''}`;
  return `<p:${tag}${m.type === 'video' && m.full ? ' fullScrn="1"' : ''}><p:cMediaNode ${attrs}><p:cTn id="${++id.n}"${m.loop ? ' repeatCount="indefinite"' : ''} fill="${m.rewind ? 'remove' : 'hold'}" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cMediaNode></p:${tag}>`;
}
/** thời lượng phát (giây) sau khi cắt */
export const playDur = (m: Media) => { const st = m.trimSt ?? 0, en = m.trimEnd && m.trimEnd > st ? m.trimEnd : m.dur ?? 0; return Math.max(0, en - st); };

/** đọc tùy chọn phát từ p:timing: spid → phần Media */
export function readMediaTiming(timing: Element | undefined): Map<string, Partial<Media>> {
  const out = new Map<string, Partial<Media>>();
  if (!timing) return out;
  const all = (el: Element, n: string) => Array.from(el.getElementsByTagNameNS('*', n));
  const spidOf = (el: Element | undefined) => (el ? all(el, 'spTgt')[0]?.getAttribute('spid') ?? '' : '');
  for (const tag of ['video', 'audio']) for (const v of all(timing, tag)) {
    const node = all(v, 'cMediaNode')[0]; if (!node) continue;
    const spid = spidOf(node); if (!spid) continue;
    const cTn = Array.from(node.children).find((c) => c.localName === 'cTn');
    const vol = node.getAttribute('vol');
    const o: Partial<Media> = { vol: vol ? Math.round(parseFloat(vol) / 1000) : 50, start: 'click' };
    if (node.getAttribute('mute') === '1' || node.getAttribute('mute') === 'true') o.mute = true;
    if (+(node.getAttribute('numSld') ?? 1) > 1) o.across = true;
    if (node.getAttribute('showWhenStopped') === '0' || node.getAttribute('showWhenStopped') === 'false') o.hide = true;
    if (cTn?.getAttribute('repeatCount') === 'indefinite') o.loop = true;
    if (cTn?.getAttribute('fill') === 'remove') o.rewind = true;
    if (v.getAttribute('fullScrn') === '1' || v.getAttribute('fullScrn') === 'true') o.full = true;
    out.set(spid, o);
  }
  // Bắt đầu: playFrom trong chuỗi chính (bấm → Theo trình tự bấm; cùng/sau hiệu ứng trước → Tự động); không có → Khi bấm vào
  for (const c of all(timing, 'cTn')) {
    if (c.getAttribute('presetClass') !== 'mediacall') continue;
    const cmd = all(c, 'cmd')[0]; if (!cmd || !/^playFrom/.test(cmd.getAttribute('cmd') ?? '')) continue;
    let p: Element | null = c.parentElement, inter = false;
    while (p) { if (p.localName === 'cTn' && p.getAttribute('nodeType') === 'interactiveSeq') inter = true; p = p.parentElement; }
    if (inter) continue;
    const spid = spidOf(cmd);
    const o = out.get(spid) ?? { vol: 50 };
    o.start = c.getAttribute('nodeType') === 'clickEffect' ? 'seq' : 'auto';
    out.set(spid, o);
  }
  return out;
}
