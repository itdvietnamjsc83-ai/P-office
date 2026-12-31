import { useContext, useLayoutEffect, useRef } from 'react';
import { ShownDocCtx } from './docs';

const kept = new WeakMap<Element, { a: Range; f: Range }>();
const at = (n: Node, o: number) => { const r = document.createRange(); r.setStart(n, o); return r; };
const hostOf = (n: Node | null) => (n?.nodeType === 1 ? (n as Element) : n?.parentElement)?.closest('.doc-host') ?? null;
/** Tài liệu chuyển sang tab khác thì cất vùng chọn chữ, quay lại thì trả đúng chỗ.
    Để nguyên vùng chọn trong phần đã ẩn, trình duyệt dò cả cây trang tìm chỗ đặt con trỏ ở MỖI khung hình
    (mở hơn mười tệp dài: 50–90 ms mỗi khung, tệp mở sau chờ hàng chục giây). Đặt TRƯỚC nội dung tài liệu để chạy trước các hiệu ứng của nó. */
export function KeepSel() {
  const shown = useContext(ShownDocCtx), me = useRef<HTMLSpanElement>(null);
  useLayoutEffect(() => {
    const host = me.current?.closest('.doc-host'), s = window.getSelection(); if (!host || !s) return;
    // thẻ mới có thể đứng trước thẻ cũ: thẻ nào chạy trước cũng cất vùng chọn của phần vừa ẩn
    const h = hostOf(s.anchorNode);
    if (h?.hasAttribute('hidden')) { if (hostOf(s.focusNode) === h) kept.set(h, { a: at(s.anchorNode!, s.anchorOffset), f: at(s.focusNode!, s.focusOffset) }); s.removeAllRanges(); }
    else if (!h && s.rangeCount && s.anchorNode!.contains(host)) s.removeAllRanges(); // thẻ vừa đóng: vùng chọn rơi ra khung chung, trình duyệt cũng dò qua mọi tài liệu ẩn
    const k = shown ? kept.get(host) : undefined; if (!k) return;
    kept.delete(host);
    if (!s.rangeCount && host.contains(k.a.startContainer) && host.contains(k.f.startContainer)) s.setBaseAndExtent(k.a.startContainer, k.a.startOffset, k.f.startContainer, k.f.startOffset);
  }, [shown]);
  return <span ref={me} hidden />;
}
