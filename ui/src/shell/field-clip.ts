/* Cắt/Sao chép/Dán của thanh lệnh khi con trỏ đang ở trong một ô nhập chữ (ô Sheet đang sửa, thanh công thức, ghi chú trang chiếu, nhận xét…):
   tác động lên CHỮ đang chọn của ô nhập, không phải lên ô tính, hình hay trang chiếu. Nút thanh lệnh không lấy con trỏ nên ô nhập vẫn đang được chọn. */
type Field = HTMLTextAreaElement | HTMLInputElement;
export function activeField(): Field | null {
  const e = document.activeElement;
  if (!(e instanceof HTMLTextAreaElement || (e instanceof HTMLInputElement && /^(text|search|url|)$/.test(e.type)))) return null;
  return e.readOnly || e.disabled || e.closest('.ribbon, .namebox') ? null : e;
}
/** true: đã xử lý (hoặc đã nhắc chọn chữ), nơi gọi không làm gì thêm */
export function fieldClip(cmd: 'cut' | 'copy', notify: (m: string) => void): boolean {
  const f = activeField(); if (!f) return false;
  if (f.selectionStart === f.selectionEnd) notify('Chọn chữ trước rồi bấm lại lệnh.'); else document.execCommand(cmd);
  return true;
}
/** Gọi trước khi chờ đọc bộ nhớ tạm; trả về hàm chèn chữ vào đúng chỗ con trỏ lúc bấm nút, null nếu không ở trong ô nhập */
export function fieldPaste(): ((text: string) => void) | null {
  const f = activeField(); if (!f) return null;
  const a = f.selectionStart ?? f.value.length, b = f.selectionEnd ?? a;
  return (text) => { if (!f.isConnected || !text) return; f.focus({ preventScroll: true }); f.setSelectionRange(a, b); document.execCommand('insertText', false, text.replace(/\r\n?/g, '\n').replace(/\n$/, '')); };
}
