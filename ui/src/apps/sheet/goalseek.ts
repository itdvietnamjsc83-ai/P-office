/* Tìm mục tiêu (Goal Seek) như Excel: đổi giá trị một ô hằng số để ô công thức đạt giá trị đích.
 * Dò bằng phương pháp cát tuyến (secant), khi đã kẹp được nghiệm thì giữ trong khoảng kẹp (chia đôi khi bước nhảy ra ngoài);
 * tối đa 100 lần lặp, coi là tìm được khi |sai lệch| ≤ 0,001 như mặc định Excel (Số lần lặp tối đa 100, Thay đổi tối đa 0,001). */
export type SeekResult = { x: number; fx: number; ok: boolean; iter: number };

export function goalSeek(f: (x: number) => number, x0: number, target: number, maxIter = 100, tol = 0.001): SeekResult {
  const g = (x: number) => { const v = f(x); return Number.isFinite(v) ? v - target : NaN; };
  const fine = Math.max(1e-12, Math.abs(target) * 1e-12);
  let best = { x: x0, gx: g(x0) };
  const keep = (x: number, gx: number) => { if (Number.isFinite(gx) && (!Number.isFinite(best.gx) || Math.abs(gx) < Math.abs(best.gx))) best = { x, gx }; };
  let a = x0, ga = best.gx;
  if (Number.isFinite(ga) && Math.abs(ga) <= fine) return { x: a, fx: ga + target, ok: true, iter: 0 };
  // điểm thứ hai: lệch 1% (hoặc 0,01 khi bằng 0)
  let b = x0 !== 0 ? x0 * 1.01 : 0.01, gb = g(b);
  keep(b, gb);
  let lo: number | null = null, hi: number | null = null, glo = NaN; // khoảng kẹp nghiệm
  const bracket = (x1: number, g1: number, x2: number, g2: number) => {
    if (Number.isFinite(g1) && Number.isFinite(g2) && Math.sign(g1) !== Math.sign(g2)) { lo = Math.min(x1, x2); hi = Math.max(x1, x2); glo = x1 < x2 ? g1 : g2; }
  };
  bracket(a, ga, b, gb);
  let iter = 1;
  for (; iter < maxIter; iter++) {
    if (Number.isFinite(gb) && Math.abs(gb) <= fine) break;
    let x: number;
    if (Number.isFinite(ga) && Number.isFinite(gb) && gb !== ga) x = b - gb * (b - a) / (gb - ga);
    else x = b + (b - a || 1) * 2; // chưa có độ dốc: thử xa hơn
    if (lo !== null && hi !== null && !(x > lo && x < hi)) x = (lo + hi) / 2;
    if (!Number.isFinite(x)) x = b * 2 + 1;
    const gx = g(x);
    keep(x, gx);
    if (lo !== null && hi !== null && Number.isFinite(gx)) {
      if (Math.sign(gx) === Math.sign(glo)) { lo = x; glo = gx; } else hi = x;
    } else bracket(b, gb, x, gx);
    if (!Number.isFinite(gx)) { // ra ngoài miền xác định: lùi về nửa đường
      b = (b + x) / 2; gb = g(b); keep(b, gb); continue;
    }
    a = b; ga = gb; b = x; gb = gx;
    if (Math.abs(b - a) <= Math.abs(b) * 1e-15 && Math.abs(gb) <= tol) break;
  }
  const ok = Number.isFinite(best.gx) && Math.abs(best.gx) <= tol;
  // làm tròn 15 chữ số có nghĩa như Excel lưu số
  const x = Number(best.x.toPrecision(15));
  const fx = f(x);
  return { x, fx: Number.isFinite(fx) ? fx : best.gx + target, ok, iter };
}
