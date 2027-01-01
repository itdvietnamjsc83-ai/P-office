/** Ảnh EMF → SVG: dựng một tệp EMF nhỏ bằng tay (khung hình rộng hơn vùng có nét vẽ, đa giác tô màu, đường dẫn Bézier, chữ, ảnh DIB) */
import { describe, it, expect } from 'vitest';
import { emfToSvg, emfDataUrl, isEmf } from '../../src/apps/writer/emf';

const rec = (type: number, ...body: (number | { f: number } | { h: number } | Uint8Array)[]): Uint8Array => {
  const parts: number[] = [];
  const u32 = (v: number) => { parts.push(v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255); };
  for (const b of body) {
    if (b instanceof Uint8Array) parts.push(...b);
    else if (typeof b === 'number') u32(b);
    else if ('f' in b) { const d = new DataView(new ArrayBuffer(4)); d.setFloat32(0, b.f, true); parts.push(d.getUint8(0), d.getUint8(1), d.getUint8(2), d.getUint8(3)); }
    else parts.push(b.h & 255, (b.h >> 8) & 255);
  }
  while (parts.length % 4) parts.push(0);
  const out = new Uint8Array(8 + parts.length); const dv = new DataView(out.buffer);
  dv.setUint32(0, type, true); dv.setUint32(4, out.length, true); out.set(parts, 8); return out;
};
const cat = (...a: Uint8Array[]) => { const o = new Uint8Array(a.reduce((n, x) => n + x.length, 0)); let p = 0; for (const x of a) { o.set(x, p); p += x.length; } return o; };
/** khung bao 10..109 × 10..59 (thiết bị); khung hình 0..40 mm × 0..20 mm; thiết bị 1000 px / 250 mm = 4 px/mm → 160 × 80 */
const header = () => { const h = rec(1, 10, 10, 109, 59, 0, 0, 4000, 2000, 0x464d4520, 0x10000, 0, 0, 0, 0, 0, 0, 1000, 1000, 250, 250); return h; };
const utf16 = (s: string) => { const u = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { u[i * 2] = s.charCodeAt(i) & 255; u[i * 2 + 1] = s.charCodeAt(i) >> 8; } return u; };

describe('EMF → SVG', () => {
  it('nhận đúng tệp EMF; tệp khác trả null', () => {
    expect(isEmf(header())).toBe(true);
    expect(emfToSvg(new Uint8Array([0x89, 0x50, 0x4e, 0x47]))).toBeNull();
    expect(emfToSvg(cat(header(), rec(14, 0, 0, 20)))).toBeNull(); // không có nét vẽ nào
  });

  it('khung nhìn theo khung hình (frame), đa giác tô theo chổi và bút, phép biến đổi nhân trái', () => {
    const emf = cat(header(),
      rec(39, 1, 0, 0x000000ff, 0),                 // chổi 1: đỏ (COLORREF 0x00BBGGRR)
      rec(37, 1), rec(37, 0x80000008),              // chọn chổi 1, bút rỗng
      rec(36, { f: 2 }, { f: 0 }, { f: 0 }, { f: 2 }, { f: 5 }, { f: 0 }, 2), // nhân trái: x' = 2x + 5, y' = 2y
      rec(86, 0, 0, 0, 0, 3, { h: 0 }, { h: 0 }, { h: 10 }, { h: 0 }, { h: 10 }, { h: 20 }), // POLYGON16 3 điểm
      rec(14, 0, 0, 20));
    const svg = emfToSvg(emf)!;
    expect(svg).toContain('viewBox="0 0 160 80"');
    expect(svg).toContain('<path d="M5 0L25 0L25 40Z" fill="rgb(255,0,0)" fill-rule="evenodd" stroke="none"/>');
    expect(emfDataUrl(emf)).toMatch(/^data:image\/svg\+xml;base64,/);
  });

  it('đường dẫn Bézier tô + viền, vùng cắt theo đường dẫn, chữ căn đường cơ sở với phông và màu', () => {
    const face = new Uint8Array(64); face.set(utf16('Times New Roman'));
    const logfont = cat(rec(0, -20 >>> 0, 0, 0, 0, 700).subarray(8), new Uint8Array([1, 0, 0, 0, 0, 0, 0, 0]), face);
    const txt = utf16('Đạt');
    const emf = cat(header(),
      rec(95, 2, 0, 0, 0, 0, 0x10000, 3, 0, 0x00ff0000, 0, 0), rec(37, 2), // bút hình học rộng 3, xanh dương
      rec(59), rec(27, 0, 0), rec(88, 0, 0, 0, 0, 3, { h: 10 }, { h: 0 }, { h: 20 }, { h: 10 }, { h: 20 }, { h: 20 }), rec(61), rec(60), rec(63, 0, 0, 0, 0),
      rec(59), rec(43, 0, 0, 50, 50), rec(60), rec(67, 5),                 // vùng cắt = hình chữ nhật
      rec(82, 3, logfont), rec(37, 3), rec(22, 24 | 6), rec(24, 0x00008000),
      rec(84, 0, 0, 0, 0, 1, { f: 1 }, { f: 1 }, 30, 40, 3, 76, 0, 0, 0, 0, 0, 0, txt),
      rec(14, 0, 0, 20));
    const svg = emfToSvg(emf)!;
    expect(svg).toContain('<path d="M0 0C10 0 20 10 20 20Z" fill="rgb(255,255,255)" fill-rule="evenodd" stroke="rgb(0,0,255)" stroke-width="3"');
    expect(svg).toMatch(/<clipPath id="c1"><path d="M0 0L50 0L50 50L0 50Z"/);
    expect(svg).toMatch(/<g clip-path="url\(#c1\)"><g transform="matrix\(1 0 0 1 0 0\)"><text x="30" y="40" font-family="Times New Roman, sans-serif" font-size="20" font-weight="bold" font-style="italic" fill="rgb\(0,128,0\)" text-anchor="middle" xml:space="preserve">Đạt<\/text>/);
  });

  it('ảnh DIB: cặp mặt nạ (SRCPAINT) + ảnh màu (SRCAND) cùng chỗ thành ảnh có mặt nạ; ảnh SRCCOPY vẽ thẳng', () => {
    const bmi = (bpp: number) => rec(0, 40, 2, 2, (bpp << 16) | 1, 0, 8, 0, 0, 0, 0).subarray(8);
    const dib = (rop: number, bpp: number) => rec(81, 0, 0, 0, 0, 20, 30, 0, 0, 2, 2, 80, 40, 120, 8, 0, rop, 40, 50, bmi(bpp), new Uint8Array(8));
    const svg = emfToSvg(cat(header(), dib(0x00ee0086, 1), dib(0x008800c6, 24), dib(0x00cc0020, 24), rec(14, 0, 0, 20)))!;
    expect(svg).toMatch(/<mask id="m1"[^>]*><image [^>]*x="20" y="30" width="40" height="50"[^>]*href="data:image\/bmp;base64,Qk/);
    expect(svg).toMatch(/<g mask="url\(#m1\)"><g><image /);
    expect((svg.match(/<image /g) ?? []).length).toBe(3);
  });

  it('BITBLT không có ảnh nguồn với PATCOPY: tô hình chữ nhật bằng chổi (nền ô, đường kẻ bảng Excel)', () => {
    const blt = (x: number, y: number, w: number, h: number, rop: number) => rec(76, 0, 0, 0, 0, x, y, w, h, rop, 0, 0, { f: 1 }, { f: 0 }, { f: 0 }, { f: 1 }, { f: 0 }, { f: 0 }, 0, 0, 0, 0, 0, 0);
    const svg = emfToSvg(cat(header(), rec(39, 1, 0, 0x00d4d4d4, 0), rec(37, 1), blt(10, 20, 100, 1, 0x00f00021), blt(0, 0, 5, 5, 0x00aa0029), rec(14, 0, 0, 20)))!;
    expect(svg).toContain('<path d="M10 20L110 20L110 21L10 21Z" fill="rgb(212,212,212)" stroke="none"/>');
    expect((svg.match(/<path /g) ?? []).length).toBe(1); // 0xAA0029 (giữ nguyên nền) không vẽ gì
  });
});
