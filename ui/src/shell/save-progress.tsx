/* Vạch tiến độ khi lưu, xuất tệp (L42-02, 01/01/2027): hiện ở giữa thanh dưới cùng ngay khi bắt đầu, kèm phần trăm, xong thì tắt.
   Số phần trăm đi theo các chặng thật của việc ghi: dựng nội dung, nén gói, thuộc tính, mật khẩu, ghi ra đĩa. Ngoài một lần lưu đang chạy thì mọi hàm báo đều không làm gì
   (bản chụp phục hồi, gửi tệp dùng chung mã ghi nhưng không hiện vạch). */
import { useSyncExternalStore } from 'react';
import { raw } from '../i18n/raw';

type Job = { name: string; pct: number };
let job: Job | null = null, view: Job | null = null, lo = 0, hi = 1, held = 0, off: ReturnType<typeof setTimeout> | undefined;
const subs = new Set<() => void>();
const emit = () => { const v = job && !held ? { ...job } : null; if (v?.pct === view?.pct && v?.name === view?.name) return; view = v; subs.forEach((f) => f()); };
/** đã xong phần f (0–1) của chặng hiện tại; không bao giờ lùi */
export const progAt = (f: number) => { if (!job) return; const p = Math.min(99, Math.round((lo + (hi - lo) * Math.max(0, Math.min(1, f))) * 100)); if (p > job.pct) { job.pct = p; emit(); } };
/** chặng kế tiếp chiếm từ a đến b (0–1) của cả việc */
export const progPart = (a: number, b: number) => { lo = a; hi = b; progAt(0); };
/** dùng làm onUpdate của JSZip: phần nén chiếm từ a đến hết chặng */
export const progZip = (a = 0) => (m: { percent: number }) => progAt(a + ((1 - a) * m.percent) / 100);
/** như progAt, rồi nhường một nhịp cho màn hình kịp vẽ trước đoạn mã dài (nhường tối đa mười mấy lần mỗi giây, sổ nhiều trang không bị chậm đi) */
let last = 0;
export const progStep = async (f: number) => { if (!job) return; progAt(f); if (performance.now() - last < 60) return; await new Promise<void>((ok) => { const t = setTimeout(ok, 40); requestAnimationFrame(() => setTimeout(() => { clearTimeout(t); ok(); })); }); last = performance.now(); };
/** đang chờ người dùng ở hộp thoại (chọn nơi lưu, hỏi ghi đè): tạm ẩn vạch */
export const progAside = async <T,>(ask: () => Promise<T>): Promise<T> => { held++; emit(); try { return await ask(); } finally { held--; emit(); } };
/** một lần lưu: fn trả về null là người dùng hủy, tắt vạch ngay; xong thì để 100% một thoáng */
export async function withProgress<T>(name: string, fn: () => Promise<T>): Promise<T> {
  if (job && !off) return fn(); // đang có việc lưu khác: không tranh vạch
  clearTimeout(off); off = undefined; const me: Job = (job = { name, pct: 0 }); lo = 0; hi = 1; last = 0; emit();
  const end = () => { if (job === me) { job = null; off = undefined; emit(); } };
  try { await progStep(0.02); const r = await fn(); if (r) { me.pct = 100; emit(); off = setTimeout(end, 900); } else end(); return r; } catch (e) { end(); throw e; }
}
export const useSaveProgress = () => useSyncExternalStore((f) => { subs.add(f); return () => { subs.delete(f); }; }, () => view);
/** vạch tiến độ trên thanh dưới cùng */
export function SaveBar() {
  const v = useSaveProgress(); if (!v) return null;
  return (
    <div className="save-bar" role="progressbar" aria-label="Đang lưu" aria-valuemin={0} aria-valuemax={100} aria-valuenow={v.pct}>
      <span>{v.pct < 100 ? 'Đang lưu' : 'Đã lưu'}</span><b>{raw(v.name)}</b><i><u style={{ transform: `scaleX(${v.pct / 100})` }} /></i><em>{v.pct}%</em>
    </div>
  );
}
