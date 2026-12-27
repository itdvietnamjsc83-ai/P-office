/* Sửa hàng loạt khối khi vùng soạn thảo tạm rời khỏi trang (27/12/2026, W129).
   Safari (bản Mac) dò lại các luật :has() quanh chỗ sửa mỗi lần thêm hoặc bớt MỘT khối trong trang đang hiện: tệp 260 trang mất 1–60 ms một
   khối, chọn cả tệp rồi giảm thụt lề đứng 95 giây. Gỡ cả vùng soạn thảo ra, sửa xong đặt lại đúng chỗ thì chỉ tính một lần. */
import { textBounds } from './painter';

/** số khối từ đó trở lên thì gỡ vùng soạn thảo ra để sửa */
const MANY = 40;

/** Chạy job (chỉ sửa nút, KHÔNG đo đạc hay đọc getComputedStyle) với vùng soạn thảo ed tạm rời trang khi có nhiều khối (n); giữ chỗ cuộn, con trỏ, vùng chọn */
export function offline<T>(ed: HTMLElement | null | undefined, n: number, job: () => T): T {
  if (!ed || n < MANY || !ed.isConnected) return job();
  const s = window.getSelection(), r = s?.rangeCount && ed.contains(s.anchorNode) && ed.contains(s.focusNode) ? s.getRangeAt(0) : null;
  const at = r ? textBounds(r) : null, back = !!s && !!r && s.anchorNode === r.endContainer && s.anchorOffset === r.endOffset && !r.collapsed;
  const had = ed.contains(document.activeElement);
  const tops: [Element, number, number][] = []; for (let e = ed.parentElement; e; e = e.parentElement) if (e.scrollTop || e.scrollLeft) tops.push([e, e.scrollTop, e.scrollLeft]);
  const spot = document.createComment(''); ed.replaceWith(spot);
  try { return job(); } finally {
    spot.replaceWith(ed);
    if (had) ed.focus({ preventScroll: true });
    if (s && at && at[0][0].isConnected && at[1][0].isConnected) { const [a, z] = back ? [at[1], at[0]] : at; try { s.setBaseAndExtent(a[0], a[1], z[0], z[1]); } catch { /* vị trí không còn hợp lệ */ } }
    for (const [e, t, l] of tops) { e.scrollTop = t; e.scrollLeft = l; }
  }
}
