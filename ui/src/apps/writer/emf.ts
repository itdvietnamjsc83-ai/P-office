/** Ảnh EMF (Enhanced Metafile – hình vẽ Visio, biểu đồ dán từ Excel… trong tệp Word) → SVG để trình duyệt hiển thị.
    Đọc các bản ghi GDI thường gặp: đa giác/đường gấp khúc/Bézier, đường dẫn (path), bút, chổi, phông, chữ, ảnh DIB, vùng cắt, phép biến đổi.
    Tệp EMF+ kép (Visio) luôn kèm bản ghi GDI tương đương nên phần EMF+ trong chú thích được bỏ qua. Tọa độ hình học được đổi sẵn sang đơn vị
    thiết bị của tệp (viewBox = khung bao ở phần đầu tệp); chữ và ảnh dùng transform để giữ xoay/co giãn. */

type M = [number, number, number, number, number, number]; // x' = a·x + c·y + e ; y' = b·x + d·y + f
type Pen = { color: string; width: number; style: number; geo: boolean };
type Brush = { color: string | null };
type Font = { h: number; weight: number; italic: boolean; underline: boolean; strike: boolean; esc: number; face: string };
type DC = { xf: M; wo: [number, number]; we: [number, number]; vo: [number, number]; ve: [number, number]; mm: number; pen: Pen; brush: Brush; font: Font; tc: string; ta: number; fill: number; cur: [number, number]; clip: string | null };

const mul = (A: M, B: M): M => [A[0] * B[0] + A[1] * B[2], A[0] * B[1] + A[1] * B[3], A[2] * B[0] + A[3] * B[2], A[2] * B[1] + A[3] * B[3], A[4] * B[0] + A[5] * B[2] + B[4], A[4] * B[1] + A[5] * B[3] + B[5]]; // A trước, B sau
const n2 = (v: number) => String(Math.round(v * 100) / 100);
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const b64 = (u: Uint8Array) => { let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, Array.from(u.subarray(i, i + 0x8000))); return btoa(s); };

export function isEmf(u: Uint8Array): boolean {
  return u.length >= 88 && u[0] === 1 && u[1] === 0 && u[2] === 0 && u[3] === 0 && u[40] === 0x20 && u[41] === 0x45 && u[42] === 0x4d && u[43] === 0x46; // bản ghi đầu = HEADER, chữ ký " EMF"
}

/** Trả về tài liệu SVG, hoặc null khi không phải EMF / không dựng được gì */
export function emfToSvg(u: Uint8Array): string | null {
  if (!isEmf(u)) return null;
  const dv = new DataView(u.buffer, u.byteOffset, u.byteLength);
  const i32 = (o: number) => dv.getInt32(o, true), u32 = (o: number) => dv.getUint32(o, true), i16 = (o: number) => dv.getInt16(o, true), f32 = (o: number) => dv.getFloat32(o, true);
  // Khung hình (frame, 0,01 mm) là vùng Word đặt vừa khung ảnh; đổi sang đơn vị thiết bị của tệp. Khung bao (bounds) chỉ là vùng có nét vẽ,
  // có thể nhỏ hơn khung hình (hình Visio có lề trống) – dùng nó thì hình bị phóng to hơn Word.
  const dvx = i32(72), dvy = i32(76), mmx = i32(80), mmy = i32(84);
  const kx = dvx > 0 && mmx > 0 ? dvx / mmx / 100 : 0, ky = dvy > 0 && mmy > 0 ? dvy / mmy / 100 : 0;
  let bl = i32(24) * kx, bt = i32(28) * ky, W = (i32(32) - i32(24)) * kx, H = (i32(36) - i32(28)) * ky;
  if (!(W > 1 && H > 1)) { bl = i32(8); bt = i32(12); W = i32(16) - bl + 1; H = i32(20) - bt + 1; }
  if (!(W > 1 && H > 1)) return null;
  const col = (o: number) => `rgb(${u[o]},${u[o + 1]},${u[o + 2]})`;
  const stockPen = (k: number): Pen => ({ color: k === 6 ? 'rgb(255,255,255)' : 'rgb(0,0,0)', width: 1, style: k === 8 ? 5 : 0, geo: false });
  const stockBrush = (k: number): Brush => ({ color: k === 5 ? null : ['rgb(255,255,255)', 'rgb(192,192,192)', 'rgb(128,128,128)', 'rgb(64,64,64)', 'rgb(0,0,0)'][k] ?? null });
  const defFont: Font = { h: 12, weight: 400, italic: false, underline: false, strike: false, esc: 0, face: 'Arial' };
  let dc: DC = { xf: [1, 0, 0, 1, 0, 0], wo: [0, 0], we: [1, 1], vo: [0, 0], ve: [1, 1], mm: 1, pen: stockPen(7), brush: stockBrush(0), font: defFont, tc: 'rgb(0,0,0)', ta: 0, fill: 1, cur: [0, 0], clip: null };
  const stack: DC[] = [];
  const objs = new Map<number, { pen?: Pen; brush?: Brush; font?: Font }>();
  const out: string[] = []; const defs: string[] = []; let nid = 0;
  /** phép biến đổi đầy đủ: đơn vị logic → thế giới → trang → thiết bị (trừ gốc khung bao) */
  const full = (): M => {
    const sx = dc.mm === 1 ? 1 : dc.ve[0] / (dc.we[0] || 1), sy = dc.mm === 1 ? 1 : dc.ve[1] / (dc.we[1] || 1);
    return mul(dc.xf, [sx, 0, 0, sy, dc.vo[0] - dc.wo[0] * sx - bl, dc.vo[1] - dc.wo[1] * sy - bt]);
  };
  const P = (T: M, x: number, y: number) => `${n2(T[0] * x + T[2] * y + T[4])} ${n2(T[1] * x + T[3] * y + T[5])}`;
  const scaleOf = (T: M) => Math.sqrt(Math.abs(T[0] * T[3] - T[1] * T[2])) || 1;
  const clipAttr = () => (dc.clip ? ` clip-path="url(#${dc.clip})"` : '');
  const strokeAttr = (T: M) => {
    const p = dc.pen; if ((p.style & 0xf) === 5) return ' stroke="none"';
    const w = Math.max(0.75, p.geo ? p.width * scaleOf(T) : Math.max(1, p.width));
    const st = p.style & 0xf; const dash = st === 1 ? [4, 3] : st === 2 ? [1, 2] : st === 3 ? [4, 2, 1, 2] : st === 4 ? [4, 2, 1, 2, 1, 2] : null;
    const cap = (p.style & 0xf00) === 0x100 ? 'square' : (p.style & 0xf00) === 0x200 ? 'butt' : 'round', join = (p.style & 0xf000) === 0x1000 ? 'bevel' : (p.style & 0xf000) === 0x2000 ? 'miter' : 'round';
    return ` stroke="${p.color}" stroke-width="${n2(w)}"${p.geo ? ` stroke-linecap="${cap}" stroke-linejoin="${join}"` : ''}${dash ? ` stroke-dasharray="${dash.map((d) => n2(d * w)).join(' ')}"` : ''}`;
  };
  const fillAttr = () => (dc.brush.color ? ` fill="${dc.brush.color}"${dc.fill === 1 ? ' fill-rule="evenodd"' : ''}` : ' fill="none"');
  const draw = (d: string, fill: boolean, stroke: boolean, T: M) => { if (d) out.push(`<path d="${d}"${fill ? fillAttr() : ' fill="none"'}${stroke ? strokeAttr(T) : ' stroke="none"'}${clipAttr()}/>`); };
  // đường dẫn (BEGINPATH … ENDPATH): gom các lệnh vẽ, đã đổi sang đơn vị thiết bị
  let inPath = false; let path = ''; let pathOpen = false;
  const addClip = (d: string, and: boolean, rule?: string) => { const id = 'c' + ++nid; defs.push(`<clipPath id="${id}"${and && dc.clip ? ` clip-path="url(#${dc.clip})"` : ''}><path d="${d}"${rule ? ` clip-rule="${rule}"` : ''}/></clipPath>`); dc.clip = id; };
  const pts = (o: number, n: number, wide: boolean): [number, number][] => { const r: [number, number][] = []; for (let k = 0; k < n; k++) r.push(wide ? [i32(o + k * 8), i32(o + k * 8 + 4)] : [i16(o + k * 4), i16(o + k * 4 + 2)]); return r; };
  const lineD = (T: M, p: [number, number][], moveFirst: boolean) => p.map((q, k) => (k === 0 && moveFirst ? 'M' : 'L') + P(T, q[0], q[1])).join('');
  const bezD = (T: M, p: [number, number][]) => { let d = ''; for (let k = 0; k + 2 < p.length; k += 3) d += `C${P(T, p[k][0], p[k][1])} ${P(T, p[k + 1][0], p[k + 1][1])} ${P(T, p[k + 2][0], p[k + 2][1])}`; return d; };
  const bmpUrl = (o: number, offBmi: number, cbBmi: number, offBits: number, cbBits: number): string | null => {
    if (!cbBmi || !cbBits || o + offBits + cbBits > u.length) return null;
    const f = new Uint8Array(14 + cbBmi + cbBits); const fd = new DataView(f.buffer);
    f[0] = 0x42; f[1] = 0x4d; fd.setUint32(2, f.length, true); fd.setUint32(10, 14 + cbBmi, true);
    f.set(u.subarray(o + offBmi, o + offBmi + cbBmi), 14); f.set(u.subarray(o + offBits, o + offBits + cbBits), 14 + cbBmi);
    return 'data:image/bmp;base64,' + b64(f);
  };
  let pendMask: { key: string; id: string } | null = null; // mặt nạ (SRCPAINT) chờ ảnh màu (SRCAND) cùng chỗ
  const image = (T: M, url: string, x: number, y: number, w: number, h: number, rop: number) => {
    const key = [x, y, w, h].join(',');
    const tag = (extra: string) => `<g${clipAttr()}><image transform="matrix(${T.map(n2).join(' ')})" x="${x}" y="${y}" width="${w}" height="${h}" preserveAspectRatio="none" href="${url}"${extra}/></g>`;
    // GDI vẽ ảnh nền trong suốt bằng một cặp: SRCPAINT mặt nạ 1 bit (trắng = vùng ảnh) rồi SRCAND ảnh màu (ngoài vùng ảnh là trắng) cùng chỗ
    if (rop === 0x00ee0086) {
      const id = 'm' + ++nid;
      defs.push(`<mask id="${id}" maskUnits="userSpaceOnUse" x="-1e5" y="-1e5" width="2e5" height="2e5"><image transform="matrix(${T.map(n2).join(' ')})" x="${x}" y="${y}" width="${w}" height="${h}" preserveAspectRatio="none" href="${url}"/></mask>`);
      pendMask = { key, id }; return;
    }
    if (rop === 0x008800c6) {
      if (pendMask && pendMask.key === key) out.push(`<g mask="url(#${pendMask.id})">${tag('')}</g>`); else out.push(tag(' style="mix-blend-mode:multiply"'));
      pendMask = null; return;
    }
    pendMask = null;
    if (rop === 0x00cc0020 || rop === 0) out.push(tag(''));
  };

  let o = 0; let drawn = 0;
  for (let guard = 0; o + 8 <= u.length && guard < 2_000_000; guard++) {
    const t = u32(o), sz = u32(o + 4); if (sz < 8 || o + sz > u.length) break;
    const T = full();
    switch (t) {
      case 14: o = u.length; continue; // EOF
      case 9: dc.we = [i32(o + 8), i32(o + 12)]; break;
      case 10: dc.wo = [i32(o + 8), i32(o + 12)]; break;
      case 11: dc.ve = [i32(o + 8), i32(o + 12)]; break;
      case 12: dc.vo = [i32(o + 8), i32(o + 12)]; break;
      case 17: dc.mm = u32(o + 8); break;
      case 19: dc.fill = u32(o + 8); break;
      case 22: dc.ta = u32(o + 8); break;
      case 24: dc.tc = col(o + 8); break;
      case 33: stack.push({ ...dc, xf: [...dc.xf] as M, wo: [...dc.wo], we: [...dc.we], vo: [...dc.vo], ve: [...dc.ve], cur: [...dc.cur] }); break;
      case 34: { let k = i32(o + 8); k = k < 0 ? -k : Math.max(0, stack.length - k + 1); let s: DC | undefined; while (k-- > 0 && stack.length) s = stack.pop(); if (s) dc = s; break; }
      case 35: dc.xf = [f32(o + 8), f32(o + 12), f32(o + 16), f32(o + 20), f32(o + 24), f32(o + 28)]; break;
      case 36: { const X: M = [f32(o + 8), f32(o + 12), f32(o + 16), f32(o + 20), f32(o + 24), f32(o + 28)]; const mode = u32(o + 32); dc.xf = mode === 1 ? [1, 0, 0, 1, 0, 0] : mode === 2 ? mul(X, dc.xf) : mode === 3 ? mul(dc.xf, X) : X; break; }
      case 38: objs.set(u32(o + 8), { pen: { style: u32(o + 12), width: i32(o + 16), color: col(o + 24), geo: true } }); break;
      case 95: objs.set(u32(o + 8), { pen: { style: u32(o + 28), width: u32(o + 32), color: col(o + 40), geo: (u32(o + 28) & 0x10000) !== 0 } }); break;
      case 39: objs.set(u32(o + 8), { brush: { color: u32(o + 12) === 1 ? null : col(o + 16) } }); break;
      case 93: case 94: objs.set(u32(o + 8), { brush: { color: 'rgb(200,200,200)' } }); break; // chổi mẫu ảnh: tô xám nhạt
      case 82: {
        let face = ''; for (let k = 0; k < 32; k++) { const ch = dv.getUint16(o + 40 + k * 2, true); if (!ch) break; face += String.fromCharCode(ch); }
        objs.set(u32(o + 8), { font: { h: i32(o + 12), esc: i32(o + 20), weight: i32(o + 28), italic: u[o + 32] !== 0, underline: u[o + 33] !== 0, strike: u[o + 34] !== 0, face: face || 'Arial' } }); break;
      }
      case 37: {
        const ih = u32(o + 8);
        if (ih & 0x80000000) { const k = ih & 0xff; if (k <= 5) dc.brush = stockBrush(k); else if (k <= 8) dc.pen = stockPen(k); else if (k >= 10 && k <= 17) dc.font = defFont; }
        else { const ob = objs.get(ih); if (ob?.pen) dc.pen = ob.pen; if (ob?.brush) dc.brush = ob.brush; if (ob?.font) dc.font = ob.font; }
        break;
      }
      case 40: objs.delete(u32(o + 8)); break;
      case 27: dc.cur = [i32(o + 8), i32(o + 12)]; if (inPath) { path += 'M' + P(T, dc.cur[0], dc.cur[1]); pathOpen = true; } break;
      case 54: { const x = i32(o + 8), y = i32(o + 12); if (inPath) { if (!pathOpen) { path += 'M' + P(T, dc.cur[0], dc.cur[1]); pathOpen = true; } path += 'L' + P(T, x, y); } else { draw(`M${P(T, dc.cur[0], dc.cur[1])}L${P(T, x, y)}`, false, true, T); drawn++; } dc.cur = [x, y]; break; }
      case 3: case 86: case 4: case 87: { // POLYGON / POLYLINE
        const wide = t < 80; const p = pts(o + 28, u32(o + 24), wide); if (!p.length) break; const poly = t === 3 || t === 86;
        const d = lineD(T, p, true) + (poly ? 'Z' : '');
        if (inPath) { path += d; pathOpen = !poly; } else { draw(d, poly, true, T); drawn++; }
        break;
      }
      case 6: case 89: { // POLYLINETO
        const p = pts(o + 28, u32(o + 24), t < 80); if (!p.length) break;
        const d0 = (!inPath || !pathOpen ? 'M' + P(T, dc.cur[0], dc.cur[1]) : '') + lineD(T, p, false);
        if (inPath) { path += d0; pathOpen = true; } else { draw(d0, false, true, T); drawn++; }
        dc.cur = p[p.length - 1]; break;
      }
      case 2: case 85: { // POLYBEZIER: điểm đầu rồi từng bộ ba
        const p = pts(o + 28, u32(o + 24), t < 80); if (p.length < 4) break;
        const d = 'M' + P(T, p[0][0], p[0][1]) + bezD(T, p.slice(1));
        if (inPath) { path += d; pathOpen = true; } else { draw(d, false, true, T); drawn++; }
        break;
      }
      case 5: case 88: { // POLYBEZIERTO
        const p = pts(o + 28, u32(o + 24), t < 80); if (p.length < 3) break;
        const d0 = (!inPath || !pathOpen ? 'M' + P(T, dc.cur[0], dc.cur[1]) : '') + bezD(T, p);
        if (inPath) { path += d0; pathOpen = true; } else { draw(d0, false, true, T); drawn++; }
        dc.cur = p[p.length - 1]; break;
      }
      case 7: case 8: case 90: case 91: { // POLYPOLYLINE / POLYPOLYGON
        const wide = t < 80; const np = u32(o + 24); const poly = t === 8 || t === 91; let po = o + 32 + np * 4; let d = '';
        for (let k = 0; k < np; k++) { const c = u32(o + 32 + k * 4); const p = pts(po, c, wide); po += c * (wide ? 8 : 4); if (p.length) d += lineD(T, p, true) + (poly ? 'Z' : ''); }
        if (inPath) path += d; else { draw(d, poly, true, T); drawn++; }
        break;
      }
      case 42: case 43: case 44: { // ELLIPSE / RECTANGLE / ROUNDRECT
        const l = i32(o + 8), tp = i32(o + 12), r = i32(o + 16), b = i32(o + 20); let d: string;
        if (t === 42) { const cx = (l + r) / 2, cy = (tp + b) / 2, rx = (r - l) / 2, ry = (b - tp) / 2, k = 0.5523; d = `M${P(T, cx + rx, cy)}C${P(T, cx + rx, cy + ry * k)} ${P(T, cx + rx * k, cy + ry)} ${P(T, cx, cy + ry)}C${P(T, cx - rx * k, cy + ry)} ${P(T, cx - rx, cy + ry * k)} ${P(T, cx - rx, cy)}C${P(T, cx - rx, cy - ry * k)} ${P(T, cx - rx * k, cy - ry)} ${P(T, cx, cy - ry)}C${P(T, cx + rx * k, cy - ry)} ${P(T, cx + rx, cy - ry * k)} ${P(T, cx + rx, cy)}Z`; }
        else d = `M${P(T, l, tp)}L${P(T, r, tp)}L${P(T, r, b)}L${P(T, l, b)}Z`;
        if (inPath) path += d; else { draw(d, true, true, T); drawn++; }
        break;
      }
      case 59: inPath = true; path = ''; pathOpen = false; break;
      case 60: inPath = false; break;
      case 61: if (path) { path += 'Z'; pathOpen = false; } break;
      case 62: draw(path, true, false, T); drawn++; path = ''; break;
      case 63: draw(path, true, true, T); drawn++; path = ''; break;
      case 64: draw(path, false, true, T); drawn++; path = ''; break;
      case 67: { const mode = u32(o + 8); if (path) addClip(path, mode === 1, dc.fill === 1 ? 'evenodd' : undefined); path = ''; break; }
      case 30: { const l = i32(o + 8), tp = i32(o + 12), r = i32(o + 16), b = i32(o + 20); addClip(`M${P(T, l, tp)}L${P(T, r, tp)}L${P(T, r, b)}L${P(T, l, b)}Z`, true); break; }
      case 75: { // EXTSELECTCLIPRGN: vùng (đơn vị thiết bị); không có dữ liệu + chế độ chép = bỏ vùng cắt
        const cb = u32(o + 8), mode = u32(o + 12);
        if (!cb) { if (mode === 5) dc.clip = null; break; }
        const n = u32(o + 16 + 8); let d = '';
        for (let k = 0; k < n && o + 48 + k * 16 + 16 <= o + sz; k++) { const q = o + 48 + k * 16; const l = n2(i32(q) - bl), tp = n2(i32(q + 4) - bt), r = n2(i32(q + 8) - bl), b = n2(i32(q + 12) - bt); d += `M${l} ${tp}L${r} ${tp}L${r} ${b}L${l} ${b}Z`; }
        if (d) addClip(d, mode === 1); break;
      }
      case 84: { // EXTTEXTOUTW
        const n = u32(o + 44), offS = u32(o + 48), opt = u32(o + 52), offDx = u32(o + 72); if (!n || o + offS + n * 2 > o + sz) break;
        let s = ''; for (let k = 0; k < n; k++) s += String.fromCharCode(dv.getUint16(o + offS + k * 2, true));
        const upd = (dc.ta & 1) !== 0; const x = upd ? dc.cur[0] : i32(o + 36), y = upd ? dc.cur[1] : i32(o + 40);
        const f = dc.font; const em = f.h < 0 ? -f.h : f.h > 0 ? f.h * 0.86 : 12;
        let adv = 0; if (offDx && o + offDx + n * 4 <= o + sz) { const step = opt & 0x2000 ? 8 : 4; for (let k = 0; k < n && o + offDx + k * step + 4 <= o + sz; k++) adv += i32(o + offDx + k * step); }
        const h = dc.ta & 6; const anchor = h === 6 ? 'middle' : h === 2 ? 'end' : 'start';
        const v = dc.ta & 24; const base = v === 24 ? '' : v === 8 ? ' dominant-baseline="text-after-edge"' : ' dominant-baseline="text-before-edge"';
        const deco = [f.underline ? 'underline' : '', f.strike ? 'line-through' : ''].filter(Boolean).join(' ');
        const rot = f.esc ? ` transform="rotate(${n2(-f.esc / 10)} ${x} ${y})"` : '';
        if (s.trim() && !(opt & 0x10)) { // 0x10: chuỗi là chỉ số nét chữ của phông, không phải ký tự – không dựng được
          out.push(`<g${clipAttr()}><g transform="matrix(${T.map(n2).join(' ')})"><text x="${x}" y="${y}"${rot} font-family="${esc(f.face)}, sans-serif" font-size="${n2(em)}"${f.weight >= 600 ? ' font-weight="bold"' : ''}${f.italic ? ' font-style="italic"' : ''}${deco ? ` text-decoration="${deco}"` : ''} fill="${dc.tc}" text-anchor="${anchor}"${base}${adv > 0 && n > 1 ? ` textLength="${adv}" lengthAdjust="spacing"` : ''} xml:space="preserve">${esc(s)}</text></g></g>`);
          drawn++;
        }
        if (upd) dc.cur = [x + adv, y];
        break;
      }
      case 81: { const url = bmpUrl(o, u32(o + 48), u32(o + 52), u32(o + 56), u32(o + 60)); if (url) { image(T, url, i32(o + 24), i32(o + 28), i32(o + 72), i32(o + 76), u32(o + 68)); drawn++; } break; }
      case 76: case 77: { // BITBLT / STRETCHBLT
        const url = bmpUrl(o, u32(o + 84), u32(o + 88), u32(o + 92), u32(o + 96)); const rop = u32(o + 40);
        if (url) { image(T, url, i32(o + 24), i32(o + 28), i32(o + 32), i32(o + 36), rop); drawn++; break; }
        // không có ảnh nguồn: PATCOPY = tô hình chữ nhật bằng chổi hiện hành (Excel vẽ nền ô và đường kẻ bảng bằng cách này); BLACKNESS/WHITENESS
        const fillCol = rop === 0x00f00021 ? dc.brush.color : rop === 0x00000042 ? 'rgb(0,0,0)' : rop === 0x00ff0062 ? 'rgb(255,255,255)' : null;
        if (fillCol) { const x = i32(o + 24), y = i32(o + 28), w = i32(o + 32), h = i32(o + 36); out.push(`<path d="M${P(T, x, y)}L${P(T, x + w, y)}L${P(T, x + w, y + h)}L${P(T, x, y + h)}Z" fill="${fillCol}" stroke="none"${clipAttr()}/>`); drawn++; }
        break;
      }
      default: break;
    }
    o += sz;
  }
  if (!drawn) return null;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${n2(W)} ${n2(H)}" width="${n2(W)}" height="${n2(H)}" preserveAspectRatio="none">${defs.length ? `<defs>${defs.join('')}</defs>` : ''}${out.join('')}</svg>`;
}

/** data URL SVG của ảnh EMF (null khi không dựng được) */
export function emfDataUrl(u: Uint8Array): string | null {
  const svg = emfToSvg(u); if (!svg) return null;
  return 'data:image/svg+xml;base64,' + b64(new TextEncoder().encode(svg));
}
