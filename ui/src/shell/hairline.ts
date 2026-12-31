/* Nét biểu tượng mảnh và sắc (góp ý 18/12): nét vẽ bằng đúng 1 điểm ảnh của màn hình ở mọi tỷ lệ hiển thị Windows
   (100%, 125%, 150%…) – nét 1,25 hay 1,5 điểm ảnh bị nhòe hai mép. Màn hình mật độ cao (Retina, ≥ 175%): nét 1 px CSS.
   CSS dùng biến --hair cùng vector-effect: non-scaling-stroke (độ dày tính theo màn hình, không theo khung 24 của biểu tượng). */
export function installHairline() {
  const set = () => {
    const d = window.devicePixelRatio || 1;
    document.documentElement.style.setProperty('--hair', (d >= 1.75 ? 1 : 1 / d).toFixed(4) + 'px');
    // nét báo trang in của Sheet: mật độ màn hình và số điểm ảnh của độ dày nét (2 ở 100–150 %, 3 ở 200 %)
    document.documentElement.style.setProperty('--dpr', String(d)); document.documentElement.style.setProperty('--dpn', String(Math.max(2, Math.round(d * 1.25))));
    // tỷ lệ đổi khi kéo cửa sổ sang màn hình khác hoặc đổi Cỡ giao diện → đặt lại
    matchMedia(`(resolution: ${d}dppx)`).addEventListener('change', set, { once: true });
  };
  set();
}
