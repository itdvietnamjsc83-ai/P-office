/* Ảnh, video, âm thanh lớn của tệp mở vào: giữ dạng nhị phân, trong tài liệu chỉ ghi địa chỉ blob:… thay cho chuỗi base64.
   Chuỗi base64 dài gấp 1,33 lần tệp và bị chép lại ở mọi bước (dựng HTML, Hoàn tác, chép ô…), tài liệu vài trăm MB ảnh mở và gõ rất chậm.
   Nơi đưa nội dung ra ngoài trang (bộ nhớ tạm, in, cửa sổ khác) gọi inlineBlobs/inlineDeep để đổi lại thành data URL. */
import JSZip, { type JSZipObject } from 'jszip';

type B64Bytes = Uint8Array & { toBase64?: () => string };
type B64Ctor = { fromBase64?: (s: string) => Uint8Array };

/** nhị phân → base64 (dùng hàm sẵn có của WebView khi có, nhanh hơn nhiều lần) */
export const bytesToB64 = (u: Uint8Array): string => {
  const n = (u as B64Bytes).toBase64; if (n) return n.call(u);
  let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode(...u.subarray(i, i + 0x8000)); return btoa(s);
};
export const b64ToBytes = (b64: string): Uint8Array => {
  const f = (Uint8Array as unknown as B64Ctor).fromBase64; if (f) { try { return f(b64); } catch { /* chuỗi có ký tự lạ: để atob báo lỗi như trước */ } }
  const bin = atob(b64); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u;
};

interface Item { mime: string; bytes: Uint8Array }
const store = new Map<string, Item>();
/** nhỏ hơn mức này thì để data URL */
const MIN = 64 * 1024;
const canBlob = () => typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function' && typeof window !== 'undefined' && typeof document !== 'undefined';

/** Địa chỉ của ảnh/phương tiện đọc từ tệp; own: danh sách để gỡ khi đóng tài liệu */
export function mediaSrc(mime: string, bytes: Uint8Array, own?: string[]): string {
  if (!own || bytes.length < MIN || !canBlob()) return `data:${mime};base64,${bytesToB64(bytes)}`;
  const u = URL.createObjectURL(new Blob([bytes as BlobPart], { type: mime }));
  store.set(u, { mime, bytes }); own.push(u);
  return u;
}
export function dropBlobs(own: string[]) { for (const u of own.splice(0)) { store.delete(u); try { URL.revokeObjectURL(u); } catch { /* đã gỡ */ } } }

/** Nội dung nhị phân của một địa chỉ data: hoặc blob: đang giữ */
export function srcData(src: string): Item | null {
  if (src.startsWith('blob:')) return store.get(src) ?? null;
  const i = src.startsWith('data:') ? src.indexOf(',') : -1; if (i < 0) return null;
  const head = src.slice(5, i); if (!/;base64$/i.test(head)) return null;
  return { mime: head.split(';')[0] || 'application/octet-stream', bytes: b64ToBytes(src.slice(i + 1)) };
}
/** Dấu nhận biết nội dung: cùng ảnh ở hai tài liệu thì giống nhau */
export function srcSig(src: string): string {
  const it = src.startsWith('blob:') || src.length > MIN ? srcData(src) : null; if (!it) return src.slice(-64);
  let h = 0; const b = it.bytes, step = Math.max(1, Math.floor(b.length / 4096)); for (let i = 0; i < b.length; i += step) h = (Math.imul(h, 31) + b[i]) | 0;
  return `${b.length}:${h}:${bytesToB64(b.slice(-48))}`;
}
const RE = /blob:[^\s"'()<>\\&]+/g;
const toData = (u: string) => { const it = store.get(u); return it ? `data:${it.mime};base64,${bytesToB64(it.bytes)}` : u; };
/** Đổi mọi địa chỉ blob: đang giữ trong một chuỗi (HTML, JSON) thành data URL */
export const inlineBlobs = (s: string): string => (store.size && s.includes('blob:') ? s.replace(RE, toData) : s);
/** Như trên, cho cả một cấu trúc dữ liệu; phần không có blob: giữ nguyên đối tượng cũ */
export function inlineDeep<T>(v: T): T {
  if (typeof v === 'string') return inlineBlobs(v) as unknown as T;
  if (!v || typeof v !== 'object' || ArrayBuffer.isView(v)) return v;
  if (Array.isArray(v)) { let hit = false; const o = v.map((x) => { const y = inlineDeep(x); if (y !== x) hit = true; return y; }); return hit ? o as unknown as T : v; }
  let out: Record<string, unknown> | null = null;
  for (const [k, x] of Object.entries(v)) { const y = inlineDeep(x); if (y !== x) (out ??= { ...v as Record<string, unknown> })[k] = y; }
  return (out ?? v) as T;
}
export type SharedBlob = [url: string, mime: string, bytes: Uint8Array];
/** Cửa sổ thứ hai, ngăn chia của cùng tài liệu: gửi kèm nội dung các địa chỉ blob: chưa gửi */
export function blobsIn(s: string, sent: Set<string>): SharedBlob[] {
  const out: SharedBlob[] = []; if (!store.size) return out;
  for (const m of s.matchAll(RE)) { const it = store.get(m[0]); if (it && !sent.has(m[0])) { sent.add(m[0]); out.push([m[0], it.mime, it.bytes]); } }
  return out;
}
export function adoptBlobs(l: SharedBlob[] | undefined) { for (const [u, mime, bytes] of l ?? []) if (!store.has(u)) store.set(u, { mime, bytes }); }

/* Giải nén ảnh ở các luồng phụ: tệp vài trăm MB ảnh mở nhanh hơn, giao diện không phải chờ. Luồng tự đóng sau vài giây không dùng. */
const INF_SRC = `onmessage = async (e) => { const [id, z] = e.data; try { const u = await new Response(new Blob([z]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer(); postMessage([id, u], [u]); } catch { postMessage([id, null]); } };`;
type InfJob = (u: ArrayBuffer | null) => void;
const inf: { w: Worker[]; jobs: Map<number, InfJob>; load: number[]; n: number; off?: number; bad: boolean } = { w: [], jobs: new Map(), load: [], n: 0, bad: false };
const infStop = () => { inf.w.forEach((w) => w.terminate()); inf.w = []; inf.load = []; for (const j of inf.jobs.values()) j(null); inf.jobs.clear(); };
function inflateOff(z: Uint8Array): Promise<ArrayBuffer | null> {
  if (inf.bad || typeof Worker !== 'function' || !canBlob()) return Promise.resolve(null);
  try {
    if (!inf.w.length) {
      const url = URL.createObjectURL(new Blob([INF_SRC], { type: 'text/javascript' }));
      const k = Math.max(1, Math.min(4, (navigator.hardwareConcurrency || 2) - 1));
      for (let i = 0; i < k; i++) {
        const w = new Worker(url); inf.w.push(w); inf.load.push(0);
        w.onmessage = (e: MessageEvent<[number, ArrayBuffer | null]>) => { const j = inf.jobs.get(e.data[0]); inf.jobs.delete(e.data[0]); inf.load[i]--; j?.(e.data[1]); };
        w.onerror = () => { inf.bad = true; infStop(); }; // WebView không cho chạy luồng phụ: mọi mục quay về cách cũ
      }
      setTimeout(() => URL.revokeObjectURL(url), 10000);
    }
    window.clearTimeout(inf.off); inf.off = window.setTimeout(function idle() { if (inf.jobs.size) inf.off = window.setTimeout(idle, 5000); else infStop(); }, 5000);
    let i = 0; inf.load.forEach((n, k) => { if (n < inf.load[i]) i = k; });
    const id = ++inf.n, c = z.slice(); inf.load[i]++;
    return new Promise((done) => { inf.jobs.set(id, done); inf.w[i].postMessage([id, c], [c.buffer]); });
  } catch { inf.bad = true; infStop(); return Promise.resolve(null); }
}

/** Đọc nhị phân một mục trong gói Office: mục lưu không nén (ảnh, video) lấy thẳng, khỏi chạy qua bộ giải nén từng khúc của JSZip */
export async function zipBytes(f: JSZipObject): Promise<Uint8Array> {
  const d = (f as unknown as { _data?: { compression?: { magic?: string }; compressedContent?: unknown; uncompressedSize?: number } })._data;
  if (d?.compression?.magic === '\x00\x00' && d.compressedContent instanceof Uint8Array && d.compressedContent.length === d.uncompressedSize) return d.compressedContent;
  // mục nén: để trình duyệt giải nén ở luồng khác, giao diện không đứng
  if (d?.compression?.magic === '\x08\x00' && d.compressedContent instanceof Uint8Array && (d.uncompressedSize ?? 0) >= MIN && typeof DecompressionStream === 'function') {
    if ((d.uncompressedSize ?? 0) >= 4 * MIN) { const o = await inflateOff(d.compressedContent); if (o && o.byteLength === d.uncompressedSize) return new Uint8Array(o); }
    try {
      const u = new Uint8Array(await new Response(new Blob([d.compressedContent as BlobPart]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());
      if (u.length === d.uncompressedSize) return u;
    } catch { /* WebView cũ: dùng cách của JSZip */ }
  }
  return f.async('uint8array');
}

const opened = new WeakMap<object, Promise<JSZip>>();
/** Mở gói Office CHỈ ĐỂ ĐỌC: thuộc tính tài liệu và nội dung cùng đọc một tệp thì chỉ phân tích gói một lần */
export function readZip(data: ArrayBuffer | Uint8Array): Promise<JSZip> {
  let z = opened.get(data);
  if (!z) { z = JSZip.loadAsync(data); opened.set(data, z); z.catch(() => opened.delete(data)); }
  return z;
}

/** Chạy việc cho từng phần tử, tối đa n việc cùng lúc: gói có hàng trăm ảnh nén được giải nén song song thay vì lần lượt */
export async function eachPar<T>(list: T[], fn: (x: T) => Promise<unknown>, n = 8): Promise<void> {
  let i = 0; const run = async () => { while (i < list.length) await fn(list[i++]); };
  await Promise.all(Array.from({ length: Math.min(n, list.length) }, run));
}

/** Nhường một nhịp cho giao diện (vẽ tiến độ, nhận nút bấm) giữa các chặng của việc dài */
export const breathe = () => new Promise<void>((r) => setTimeout(r));
