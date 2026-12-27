/** Ảnh cùng dòng bị xoay: Word chừa chỗ theo khung đã xoay (ảnh ngang xoay 90° chiếm chỗ như ảnh dọc). transform của CSS không đổi chỗ chừa
 *  nên bù bằng lề ngoài: dương khi khung xoay lớn hơn, âm khi nhỏ hơn. Trả về '' khi góc xoay không làm đổi khung. */
export function rotMargin(w: number, h: number, deg: number): string {
  const a = (deg * Math.PI) / 180, c = Math.abs(Math.cos(a)), s = Math.abs(Math.sin(a));
  if (s < 1e-3 || !(w > 0 && h > 0)) return '';
  const r = (v: number) => Math.round(v * 50) / 100; // nửa phần chênh mỗi bên, làm tròn 0,01 px
  return `${r(w * s + h * c - h)}px ${r(w * c + h * s - w)}px`;
}
