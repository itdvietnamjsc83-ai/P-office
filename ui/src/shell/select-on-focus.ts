/* Ô nhập tự bôi đen hết khi được bấm vào (hộp tên của Sheet, ô số trong hộp thoại…): WebKit (bản macOS) đặt con trỏ SAU sự kiện focus nên vùng
   bôi đen mất ngay, gõ địa chỉ mới bị nối vào địa chỉ cũ. Nhớ ô vừa tự bôi đen, nhả chuột mà không kéo chọn thì bôi đen lại. */
type Inp = HTMLInputElement | HTMLTextAreaElement;
const isInp = (e: EventTarget | null): e is Inp => e instanceof HTMLInputElement || e instanceof HTMLTextAreaElement;

export function installSelectOnFocus() {
  let down: EventTarget | null = null, all: Inp | null = null;
  const again = () => { if (all && document.activeElement === all && all.value && all.selectionStart === all.selectionEnd) all.select(); };
  window.addEventListener('mousedown', (e) => { all = null; down = e.button === 0 && e.target !== document.activeElement ? e.target : null; }, true);
  // window, pha nổi: chạy sau onFocus của React
  window.addEventListener('focusin', (e) => { const t = e.target; if (isInp(t) && t === down && t.value && t.selectionStart === 0 && t.selectionEnd === t.value.length) all = t; });
  window.addEventListener('focusout', () => { all = null; }, true);
  window.addEventListener('mouseup', (e) => {
    down = null;
    // bấm rồi kéo chọn một phần: giữ phần đang chọn
    if (all && (e.target !== all || (all.selectionStart !== all.selectionEnd && all.selectionEnd! - all.selectionStart! < all.value.length))) all = null;
    if (all) { again(); setTimeout(again, 0); }
  });
  // WebKit còn bỏ vùng bôi đen một lần nữa sau sự kiện click (ô có danh sách gợi ý): phím đầu tiên phải thay cả nội dung cũ
  window.addEventListener('keydown', () => { again(); all = null; }, true);
}
