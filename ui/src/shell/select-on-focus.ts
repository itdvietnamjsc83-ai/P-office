/* Ô nhập tự bôi đen hết khi được bấm vào (hộp tên của Sheet, ô số trong hộp thoại…): WebKit (bản macOS) đặt con trỏ SAU sự kiện focus nên vùng
   bôi đen mất ngay, gõ địa chỉ mới bị nối vào địa chỉ cũ. Nhớ ô vừa tự bôi đen, nhả chuột mà không kéo chọn thì bôi đen lại. */
type Inp = HTMLInputElement | HTMLTextAreaElement;
const isInp = (e: EventTarget | null): e is Inp => e instanceof HTMLInputElement || e instanceof HTMLTextAreaElement;

export function installSelectOnFocus() {
  let down: EventTarget | null = null, all: Inp | null = null;
  window.addEventListener('mousedown', (e) => { all = null; down = e.button === 0 && e.target !== document.activeElement ? e.target : null; }, true);
  // window, pha nổi: chạy sau onFocus của React
  window.addEventListener('focusin', (e) => { const t = e.target; if (isInp(t) && t === down && t.value && t.selectionStart === 0 && t.selectionEnd === t.value.length) all = t; });
  window.addEventListener('mouseup', (e) => {
    const t = all; all = down = null;
    if (t && e.target === t && document.activeElement === t && t.selectionStart === t.selectionEnd) t.select();
  });
}
