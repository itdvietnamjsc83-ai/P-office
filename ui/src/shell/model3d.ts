/** Mô hình 3D: đọc GLB, STL, OBJ; vẽ ra ảnh bằng bộ tô tam giác tự viết (không cần WebGL, chạy giống nhau trên mọi máy); đổi STL, OBJ sang GLB.
 *  Quy ước theo Office (am3d): mô hình thu về cạnh dài nhất = 1, trục Y hướng lên, xoay R = Rz·Ry·Rx, ống kính 45°, máy ảnh cách vừa trọn hình cầu bao. */
export type Tex = { w: number; h: number; d: Uint8ClampedArray };
/** Mỗi tam giác: 9 toạ độ, 9 thành phần pháp tuyến, màu tuyến tính 3 đỉnh ×3, toạ độ ảnh 6 (khi có ảnh phủ) */
export type Mesh = { n: number; pos: Float32Array; nor: Float32Array; col: Float32Array; uv: Float32Array | null; tex: Int16Array; imgs: (Tex | null)[]; c: [number, number, number]; size: number; rad: number };
/** Góc nhìn: ba góc xoay (độ) và k = cạnh khung nhìn / cạnh ngắn của khung hình */
export type View = [ax: number, ay: number, az: number, k: number];
type M3 = number[];
const RAD = Math.PI / 180, MAX_TRI = 3e6;
export const FOV = 45, CAM = 0.5 / Math.sin((FOV / 2) * RAD); // khoảng cách máy ảnh theo đường kính hình cầu bao

/* ---------- góc xoay ---------- */
const mul = (a: M3, b: M3): M3 => { const o: M3 = []; for (let i = 0; i < 3; i++) for (let j = 0; j < 3; j++) o.push(a[i * 3] * b[j] + a[i * 3 + 1] * b[3 + j] + a[i * 3 + 2] * b[6 + j]); return o; };
const rx = (a: number): M3 => { const c = Math.cos(a), s = Math.sin(a); return [1, 0, 0, 0, c, -s, 0, s, c]; };
const ry = (a: number): M3 => { const c = Math.cos(a), s = Math.sin(a); return [c, 0, s, 0, 1, 0, -s, 0, c]; };
const rz = (a: number): M3 => { const c = Math.cos(a), s = Math.sin(a); return [c, -s, 0, s, c, 0, 0, 0, 1]; };
export const viewMat = (v: View): M3 => mul(rz(v[2] * RAD), mul(ry(v[1] * RAD), rx(v[0] * RAD)));
const r2 = (x: number) => Math.round(x * 100) / 100 || 0;
export const matView = (m: M3, k: number): View => {
  const s = Math.max(-1, Math.min(1, -m[6]));
  return Math.abs(s) > 0.99999 ? [r2(Math.atan2(-m[5], m[4]) / RAD), r2(Math.asin(s) / RAD), 0, k] : [r2(Math.atan2(m[7], m[8]) / RAD), r2(Math.asin(s) / RAD), r2(Math.atan2(m[3], m[0]) / RAD), k];
};
/** Quay quanh trục đứng rồi ngả xuống (độ) */
export const lookFrom = (yaw: number, pitch: number, k = 1): View => matView(mul(rx(pitch * RAD), ry(yaw * RAD)), k);
export const DEF_VIEW: View = lookFrom(-40, 17.5);
/** Kéo dx, dy điểm ảnh trên màn hình: 180° cho mỗi cạnh ngắn của khung. Kéo ngang quay quanh trục đứng của mô hình (mô hình không bị nghiêng), kéo dọc thì ngả */
export const turn = (v: View, dx: number, dy: number, side: number): View => { const f = Math.PI / Math.max(40, side); return matView(mul(rx(dy * f), mul(viewMat(v), ry(dx * f))), v[3]); };
export const viewStr = (v: View) => v.join(',');
export const parseView = (s: string | null | undefined): View => { const q = (s ?? '').split(',').map(Number); return q.length === 4 && q.every(Number.isFinite) && q[3] > 0 ? q as View : DEF_VIEW; };

/* ---------- gom tam giác ---------- */
type Part = { pos: ArrayLike<number>; nor?: ArrayLike<number> | null; uv?: ArrayLike<number> | null; vc?: { d: ArrayLike<number>; n: number; k: number } | null; idx?: ArrayLike<number> | null; base: number[]; tex: number; m?: number[] };
function build(parts: Part[], imgs: (Tex | null)[]): Mesh {
  let n = 0; for (const p of parts) n += Math.floor((p.idx ? p.idx.length : p.pos.length / 3) / 3);
  if (!n) throw new Error('Tệp không có bề mặt nào để vẽ.');
  if (n > MAX_TRI) throw new Error('Mô hình quá nhiều chi tiết (trên 3 triệu mặt).');
  const pos = new Float32Array(n * 9), nor = new Float32Array(n * 9), col = new Float32Array(n * 9), tex = new Int16Array(n).fill(-1), uv = parts.some((p) => p.uv && p.tex >= 0) ? new Float32Array(n * 6) : null;
  let t = 0; const lo = [Infinity, Infinity, Infinity], hi = [-Infinity, -Infinity, -Infinity];
  for (const p of parts) {
    const m = p.m, k = Math.floor((p.idx ? p.idx.length : p.pos.length / 3) / 3), nv = p.pos.length / 3; // m: ma trận 4×4 theo cột
    // pháp tuyến đổi theo ma trận phụ hợp của phần 3×3 (đúng cả khi co giãn lệch)
    const nm = m && [m[5] * m[10] - m[6] * m[9], m[6] * m[8] - m[4] * m[10], m[4] * m[9] - m[5] * m[8], m[2] * m[9] - m[1] * m[10], m[0] * m[10] - m[2] * m[8], m[1] * m[8] - m[0] * m[9], m[1] * m[6] - m[2] * m[5], m[2] * m[4] - m[0] * m[6], m[0] * m[5] - m[1] * m[4]];
    for (let f = 0; f < k; f++) {
      const o = t * 9; let bad = false;
      for (let j = 0; j < 3; j++) {
        const v = p.idx ? p.idx[f * 3 + j] : f * 3 + j; if (v < 0 || v >= nv) { bad = true; break; }
        let x = p.pos[v * 3], y = p.pos[v * 3 + 1], z = p.pos[v * 3 + 2];
        if (m) [x, y, z] = [m[0] * x + m[4] * y + m[8] * z + m[12], m[1] * x + m[5] * y + m[9] * z + m[13], m[2] * x + m[6] * y + m[10] * z + m[14]];
        if (!Number.isFinite(x + y + z)) { bad = true; break; }
        pos[o + j * 3] = x; pos[o + j * 3 + 1] = y; pos[o + j * 3 + 2] = z;
        if (p.nor) { let a = p.nor[v * 3], b = p.nor[v * 3 + 1], c = p.nor[v * 3 + 2]; if (nm) [a, b, c] = [nm[0] * a + nm[1] * b + nm[2] * c, nm[3] * a + nm[4] * b + nm[5] * c, nm[6] * a + nm[7] * b + nm[8] * c]; const l = Math.hypot(a, b, c) || 1; nor[o + j * 3] = a / l; nor[o + j * 3 + 1] = b / l; nor[o + j * 3 + 2] = c / l; }
        for (let q = 0; q < 3; q++) col[o + j * 3 + q] = p.base[q] * (p.vc ? p.vc.d[v * p.vc.n + q] * p.vc.k : 1);
        if (uv && p.uv && p.tex >= 0) { uv[t * 6 + j * 2] = p.uv[v * 2]; uv[t * 6 + j * 2 + 1] = p.uv[v * 2 + 1]; }
      }
      if (bad) continue;
      const ux = pos[o + 3] - pos[o], uy = pos[o + 4] - pos[o + 1], uz = pos[o + 5] - pos[o + 2], vx = pos[o + 6] - pos[o], vy = pos[o + 7] - pos[o + 1], vz = pos[o + 8] - pos[o + 2];
      const a = uy * vz - uz * vy, b = uz * vx - ux * vz, c = ux * vy - uy * vx, l = Math.hypot(a, b, c); if (!l) continue;
      for (let j = 0; j < 3; j++) { const q = o + j * 3; if (!p.nor || !(nor[q] || nor[q + 1] || nor[q + 2])) { nor[q] = a / l; nor[q + 1] = b / l; nor[q + 2] = c / l; } for (let e = 0; e < 3; e++) { lo[e] = Math.min(lo[e], pos[q + e]); hi[e] = Math.max(hi[e], pos[q + e]); } }
      if (p.uv && p.tex >= 0) tex[t] = p.tex;
      t++;
    }
  }
  if (!t) throw new Error('Tệp không có bề mặt nào để vẽ.');
  const c = [0, 1, 2].map((e) => (lo[e] + hi[e]) / 2) as [number, number, number], size = Math.max(...[0, 1, 2].map((e) => hi[e] - lo[e]));
  let rad = 0; for (let i = 0; i < t * 9; i += 3) rad = Math.max(rad, (pos[i] - c[0]) ** 2 + (pos[i + 1] - c[1]) ** 2 + (pos[i + 2] - c[2]) ** 2);
  return { n: t, pos, nor, col, uv, tex, imgs, c, size, rad: Math.sqrt(rad) };
}
const lin = (v: number) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4);
const GREY = [0.42, 0.47, 0.55].map(lin);

/* ---------- GLB (glTF 2.0) ---------- */
type J = Record<string, any>; // eslint-disable-line @typescript-eslint/no-explicit-any
const CTYPE: Record<number, [number, (b: ArrayBuffer, o: number, n: number) => ArrayLike<number>, number]> = {
  5120: [1, (b, o, n) => new Int8Array(b, o, n), 1 / 127], 5121: [1, (b, o, n) => new Uint8Array(b, o, n), 1 / 255], 5122: [2, (b, o, n) => new Int16Array(b, o, n), 1 / 32767],
  5123: [2, (b, o, n) => new Uint16Array(b, o, n), 1 / 65535], 5125: [4, (b, o, n) => new Uint32Array(b, o, n), 1], 5126: [4, (b, o, n) => new Float32Array(b, o, n), 1],
};
const NCOMP: Record<string, number> = { SCALAR: 1, VEC2: 2, VEC3: 3, VEC4: 4 };
function glbJson(u: Uint8Array): [J, Uint8Array] {
  const dv = new DataView(u.buffer, u.byteOffset, u.byteLength); if (u.length < 20 || dv.getUint32(0, true) !== 0x46546c67) throw new Error('Tệp .glb không đúng dạng.');
  if (dv.getUint32(4, true) !== 2) throw new Error('Chỉ đọc được tệp .glb phiên bản 2.');
  let o = 12, js: J | null = null, bin: Uint8Array = new Uint8Array(0);
  while (o + 8 <= u.length) { const l = dv.getUint32(o, true), t = dv.getUint32(o + 4, true), d = u.subarray(o + 8, o + 8 + l); if (t === 0x4e4f534a) js = JSON.parse(new TextDecoder().decode(d)); else if (t === 0x004e4942 && !bin.length) bin = d; o += 8 + l + ((4 - (l % 4)) % 4); }
  if (!js) throw new Error('Tệp .glb không đúng dạng.');
  return [js, bin];
}
const texOf = async (bytes: Uint8Array, mime: string): Promise<Tex | null> => {
  try {
    const b = await createImageBitmap(new Blob([bytes as BlobPart], { type: mime })), k = Math.min(1, 1024 / Math.max(b.width, b.height)), w = Math.max(1, Math.round(b.width * k)), h = Math.max(1, Math.round(b.height * k));
    const c = document.createElement('canvas'); c.width = w; c.height = h; const g = c.getContext('2d', { willReadFrequently: true })!; g.drawImage(b, 0, 0, w, h); b.close(); return { w, h, d: g.getImageData(0, 0, w, h).data };
  } catch { return null; }
};
async function readGlb(u: Uint8Array): Promise<Mesh> {
  const [js, bin] = glbJson(u);
  if ((js.extensionsRequired ?? []).some((x: string) => /draco|meshopt/i.test(x))) throw new Error('Tệp .glb này nén hình khối (Draco, Meshopt) nên chưa đọc được. Hãy xuất lại không nén.');
  const acc = (i: number | undefined): { d: ArrayLike<number>; n: number; k: number } | null => {
    if (i === undefined) return null; const a = js.accessors[i], n = NCOMP[a.type], ct = CTYPE[a.componentType]; if (!n || !ct || a.sparse || a.bufferView === undefined) return null;
    const bv = js.bufferViews[a.bufferView]; if (bv.buffer) return null; const st = bv.byteStride || ct[0] * n, off = (bv.byteOffset ?? 0) + (a.byteOffset ?? 0), need = a.count ? (a.count - 1) * st + ct[0] * n : 0;
    if (off + need > bin.length) throw new Error('Tệp .glb bị thiếu dữ liệu.');
    const b = bin.slice(off, off + need).buffer, k = a.normalized ? ct[2] : 1;
    if (st === ct[0] * n) return { d: ct[1](b, 0, a.count * n), n, k };
    if (st % ct[0]) return null;
    const s = ct[1](b, 0, need / ct[0]), d = new Float64Array(a.count * n); for (let r = 0; r < a.count; r++) for (let q = 0; q < n; q++) d[r * n + q] = s[(r * st) / ct[0] + q];
    return { d, n, k };
  };
  const sc = (a: { d: ArrayLike<number>; k: number } | null) => (a && a.k !== 1 ? Float32Array.from(a.d as ArrayLike<number>, (x) => x * a.k) : a?.d ?? null);
  const parts: Part[] = [], used = new Set<number>();
  const local = (n: J): number[] => {
    if (n.matrix) return n.matrix; const [x, y, z, w] = n.rotation ?? [0, 0, 0, 1], [a, b, c] = n.scale ?? [1, 1, 1], t = n.translation ?? [0, 0, 0];
    return [(1 - 2 * (y * y + z * z)) * a, 2 * (x * y + z * w) * a, 2 * (x * z - y * w) * a, 0, 2 * (x * y - z * w) * b, (1 - 2 * (x * x + z * z)) * b, 2 * (y * z + x * w) * b, 0, 2 * (x * z + y * w) * c, 2 * (y * z - x * w) * c, (1 - 2 * (x * x + y * y)) * c, 0, t[0], t[1], t[2], 1];
  };
  const m4 = (a: number[], b: number[]) => { const o = new Array(16).fill(0); for (let c = 0; c < 4; c++) for (let r = 0; r < 4; r++) for (let k = 0; k < 4; k++) o[c * 4 + r] += a[k * 4 + r] * b[c * 4 + k]; return o; };
  const walk = (i: number, m: number[], d: number) => {
    const n = js.nodes?.[i]; if (!n || d > 64) return; const w = m4(m, local(n));
    if (n.mesh !== undefined) for (const p of js.meshes[n.mesh].primitives as J[]) {
      const mode = p.mode ?? 4, pa = acc(p.attributes?.POSITION); if (!pa || mode < 4) continue;
      let idx: ArrayLike<number> | null = acc(p.indices)?.d ?? null;
      if (mode > 4) { const s = idx ?? Array.from({ length: pa.d.length / 3 }, (_, q) => q), o: number[] = []; for (let q = 2; q < s.length; q++) { if (mode === 6) o.push(s[0], s[q - 1], s[q]); else if (q % 2) o.push(s[q - 1], s[q - 2], s[q]); else o.push(s[q - 2], s[q - 1], s[q]); } idx = o; }
      const mt: J = js.materials?.[p.material] ?? {}, pbr: J = mt.pbrMetallicRoughness ?? {}, sg: J | undefined = mt.extensions?.KHR_materials_pbrSpecularGlossiness, f = pbr.baseColorFactor ?? sg?.diffuseFactor ?? (p.material === undefined && !p.attributes.COLOR_0 ? [...GREY, 1] : [1, 1, 1, 1]);
      if (mt.alphaMode === 'BLEND' && f[3] < 0.15) continue; // lớp gần như trong suốt
      const ti = pbr.baseColorTexture ?? sg?.diffuseTexture, im = ti ? js.textures?.[ti.index]?.source : undefined; if (im !== undefined) used.add(im);
      parts.push({ pos: sc(pa)!, nor: sc(acc(p.attributes.NORMAL)), uv: ti ? sc(acc(p.attributes[`TEXCOORD_${ti.texCoord ?? 0}`])) : null, vc: acc(p.attributes.COLOR_0), idx, base: f, tex: im ?? -1, m: w });
    }
    for (const c of n.children ?? []) walk(c, w, d + 1);
  };
  const I = [1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1], roots: number[] = js.scenes?.[js.scene ?? 0]?.nodes ?? (js.nodes ?? []).map((_: J, i: number) => i).filter((i: number) => !(js.nodes as J[]).some((n) => n.children?.includes(i)));
  roots.forEach((r) => walk(r, I, 0));
  const imgs: (Tex | null)[] = []; for (const i of used) { const g = js.images[i], bv = js.bufferViews?.[g.bufferView]; imgs[i] = bv ? await texOf(bin.slice(bv.byteOffset ?? 0, (bv.byteOffset ?? 0) + bv.byteLength), g.mimeType ?? 'image/png') : null; }
  return build(parts, imgs);
}

/* ---------- STL, OBJ ---------- */
function readStl(u: Uint8Array): Part[] {
  const dv = new DataView(u.buffer, u.byteOffset, u.byteLength), n = u.length >= 84 ? dv.getUint32(80, true) : 0, pos: number[] = [];
  // STL quen dùng trục Z hướng lên → đổi sang Y hướng lên: (x, z, −y)
  const put = (x: number, y: number, z: number) => pos.push(x, z, -y);
  if (n && 84 + n * 50 <= u.length && !(u.length !== 84 + n * 50 && /^\s*solid/.test(new TextDecoder().decode(u.subarray(0, 80))))) { if (n > MAX_TRI) throw new Error('Mô hình quá nhiều chi tiết (trên 3 triệu mặt).'); for (let i = 0; i < n; i++) for (let j = 0; j < 3; j++) { const o = 84 + i * 50 + 12 + j * 12; put(dv.getFloat32(o, true), dv.getFloat32(o + 4, true), dv.getFloat32(o + 8, true)); } }
  else for (const m of new TextDecoder().decode(u).matchAll(/vertex\s+(\S+)\s+(\S+)\s+(\S+)/g)) put(+m[1], +m[2], +m[3]);
  return [{ pos: new Float32Array(pos), base: GREY, tex: -1 }];
}
function readObj(u: Uint8Array): Part[] {
  const v: number[] = [], vn: number[] = [], vc: number[] = [], pos: number[] = [], nor: number[] = [], col: number[] = []; let hasN = true, hasC = false;
  for (const ln of new TextDecoder().decode(u).replace(/\\\r?\n/g, ' ').split('\n')) {
    const q = ln.trim().split(/\s+/);
    if (q[0] === 'v') { v.push(+q[1], +q[2], +q[3]); if (q.length >= 7) { hasC = true; vc.push(lin(+q[4]), lin(+q[5]), lin(+q[6])); } else vc.push(...GREY); }
    else if (q[0] === 'vn') vn.push(+q[1], +q[2], +q[3]);
    else if (q[0] === 'f') {
      const c = q.slice(1).map((s) => { const a = s.split('/'), i = +a[0], k = a[2] ? +a[2] : 0; return [i < 0 ? v.length / 3 + i : i - 1, k < 0 ? vn.length / 3 + k : k - 1]; });
      for (let i = 2; i < c.length; i++) for (const [a, b] of [c[0], c[i - 1], c[i]]) { pos.push(v[a * 3], v[a * 3 + 1], v[a * 3 + 2]); col.push(vc[a * 3], vc[a * 3 + 1], vc[a * 3 + 2]); if (b >= 0 && b * 3 < vn.length) nor.push(vn[b * 3], vn[b * 3 + 1], vn[b * 3 + 2]); else { hasN = false; nor.push(0, 0, 0); } }
      if (pos.length > MAX_TRI * 9) throw new Error('Mô hình quá nhiều chi tiết (trên 3 triệu mặt).');
    }
  }
  return [{ pos: new Float32Array(pos), nor: hasN || nor.some(Boolean) ? new Float32Array(nor) : null, vc: hasC ? { d: new Float32Array(col), n: 3, k: 1 } : null, base: hasC ? [1, 1, 1] : GREY, tex: -1 }];
}
/** Tệp STL, OBJ → GLB (dạng duy nhất Office nhận trong tệp) */
function writeGlb(m: Mesh, colored: boolean): Uint8Array {
  const n = m.n * 3, buf = [m.pos.subarray(0, n * 3), m.nor.subarray(0, n * 3), ...(colored ? [m.col.subarray(0, n * 3)] : [])], len = n * 12, lo = [Infinity, Infinity, Infinity], hi = [-Infinity, -Infinity, -Infinity];
  for (let i = 0; i < n * 3; i++) { const e = i % 3; if (m.pos[i] < lo[e]) lo[e] = m.pos[i]; if (m.pos[i] > hi[e]) hi[e] = m.pos[i]; }
  const js = { asset: { version: '2.0', generator: 'P.OFFICE' }, scene: 0, scenes: [{ nodes: [0] }], nodes: [{ mesh: 0 }], meshes: [{ primitives: [{ attributes: { POSITION: 0, NORMAL: 1, ...(colored ? { COLOR_0: 2 } : {}) }, material: 0 }] }],
    materials: [{ pbrMetallicRoughness: { baseColorFactor: colored ? [1, 1, 1, 1] : [...GREY, 1], metallicFactor: 0, roughnessFactor: 0.8 }, doubleSided: true }],
    accessors: buf.map((_, i) => ({ bufferView: i, componentType: 5126, count: n, type: 'VEC3', ...(i ? {} : { min: lo, max: hi }) })), bufferViews: buf.map((_, i) => ({ buffer: 0, byteOffset: i * len, byteLength: len, target: 34962 })), buffers: [{ byteLength: len * buf.length }] };
  let j = new TextEncoder().encode(JSON.stringify(js)); if (j.length % 4) { const x = new Uint8Array(j.length + 4 - (j.length % 4)).fill(32); x.set(j); j = x; }
  const total = 28 + j.length + len * buf.length, out = new Uint8Array(total), dv = new DataView(out.buffer);
  dv.setUint32(0, 0x46546c67, true); dv.setUint32(4, 2, true); dv.setUint32(8, total, true); dv.setUint32(12, j.length, true); dv.setUint32(16, 0x4e4f534a, true); out.set(j, 20);
  dv.setUint32(20 + j.length, len * buf.length, true); dv.setUint32(24 + j.length, 0x004e4942, true);
  buf.forEach((b, i) => out.set(new Uint8Array(b.buffer, b.byteOffset, len), 28 + j.length + i * len));
  return out;
}
/** Đọc tệp người dùng chọn → lưới để vẽ và GLB để lưu */
export async function openModel(name: string, u: Uint8Array): Promise<{ mesh: Mesh; glb: Uint8Array }> {
  const ext = name.toLowerCase().split('.').pop();
  if (ext === 'glb') return { mesh: await readGlb(u), glb: u };
  if (ext !== 'stl' && ext !== 'obj') throw new Error('Chỉ chèn được tệp .glb, .stl, .obj.');
  const p = ext === 'stl' ? readStl(u) : readObj(u), mesh = build(p, []); return { mesh, glb: writeGlb(mesh, !!p[0].vc) };
}
export const glbMesh = readGlb;

/* ---------- vẽ ---------- */
const SRGB = (() => { const t = new Uint8Array(4097); for (let i = 0; i <= 4096; i++) { const v = i / 4096; t[i] = Math.round(255 * (v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055)); } return t; })();
const LIN = Float32Array.from({ length: 256 }, (_, i) => lin(i / 255));
const L1 = [0.45, 0.65, 0.61], L2 = [-0.7, 0.15, 0.7];
/** Vẽ w×h điểm ảnh, nền trong suốt */
export function renderModel(m: Mesh, v: View, w: number, h: number): ImageData {
  const im = new ImageData(w, h), px = im.data, zb = new Float32Array(w * h), R = viewMat(v), s = 1 / m.size, rad = m.rad * s, D = 2 * rad * CAM, side = Math.min(w, h) * v[3], F = side / 2 / Math.tan((FOV / 2) * RAD), cx = w / 2, cy = h / 2;
  const X = [0, 0, 0], Y = [0, 0, 0], W = [0, 0, 0], N = new Float64Array(9), C = m.col, sh = [0, 0, 0];
  for (let t = 0; t < m.n; t++) {
    const o = t * 9; let skip = false;
    for (let j = 0; j < 3; j++) {
      const q = o + j * 3, a = (m.pos[q] - m.c[0]) * s, b = (m.pos[q + 1] - m.c[1]) * s, c = (m.pos[q + 2] - m.c[2]) * s;
      const z = D - (R[6] * a + R[7] * b + R[8] * c); if (z < 1e-3) { skip = true; break; }
      const iw = 1 / z; X[j] = cx + (R[0] * a + R[1] * b + R[2] * c) * F * iw; Y[j] = cy - (R[3] * a + R[4] * b + R[5] * c) * F * iw; W[j] = iw;
    }
    if (skip) continue;
    const area = (X[1] - X[0]) * (Y[2] - Y[0]) - (X[2] - X[0]) * (Y[1] - Y[0]); if (!area) continue;
    const x0 = Math.max(0, Math.ceil(Math.min(X[0], X[1], X[2]) - 0.5)), x1 = Math.min(w - 1, Math.floor(Math.max(X[0], X[1], X[2]) - 0.5)), y0 = Math.max(0, Math.ceil(Math.min(Y[0], Y[1], Y[2]) - 0.5)), y1 = Math.min(h - 1, Math.floor(Math.max(Y[0], Y[1], Y[2]) - 0.5));
    if (x0 > x1 || y0 > y1) continue;
    const back = area > 0 ? -1 : 1; // mặt sau: lật pháp tuyến, bề mặt nào cũng thấy
    for (let j = 0; j < 3; j++) {
      const q = o + j * 3, a = m.nor[q], b = m.nor[q + 1], c = m.nor[q + 2]; let nx = R[0] * a + R[1] * b + R[2] * c, ny = R[3] * a + R[4] * b + R[5] * c, nz = R[6] * a + R[7] * b + R[8] * c;
      if (back < 0 && nz < 0) { nx = -nx; ny = -ny; nz = -nz; }
      N[j * 3] = nx; N[j * 3 + 1] = ny; N[j * 3 + 2] = nz;
      sh[j] = 0.34 + 0.1 * ny + 0.62 * Math.max(0, nx * L1[0] + ny * L1[1] + nz * L1[2]) + 0.2 * Math.max(0, nx * L2[0] + ny * L2[1] + nz * L2[2]);
    }
    const tx = m.tex[t] >= 0 ? m.imgs[m.tex[t]] : null, U = m.uv, k = 1 / area, dx0 = (Y[1] - Y[2]) * k, dx1 = (Y[2] - Y[0]) * k;
    for (let y = y0; y <= y1; y++) {
      const py = y + 0.5; let px0 = x0 + 0.5, a = ((X[2] - X[1]) * (py - Y[1]) - (Y[2] - Y[1]) * (px0 - X[1])) * k, b = ((X[0] - X[2]) * (py - Y[2]) - (Y[0] - Y[2]) * (px0 - X[2])) * k, i = y * w + x0;
      for (let x = x0; x <= x1; x++, i++, a += dx0, b += dx1, px0++) {
        const c = 1 - a - b; if (a < 0 || b < 0 || c < 0) continue;
        const iw = a * W[0] + b * W[1] + c * W[2]; if (iw <= zb[i]) continue;
        const A = (a * W[0]) / iw, B = (b * W[1]) / iw, G = 1 - A - B, l = A * sh[0] + B * sh[1] + G * sh[2];
        let r = A * C[o] + B * C[o + 3] + G * C[o + 6], g = A * C[o + 1] + B * C[o + 4] + G * C[o + 7], e = A * C[o + 2] + B * C[o + 5] + G * C[o + 8];
        if (tx && U) { const f = t * 6; let u = A * U[f] + B * U[f + 2] + G * U[f + 4], v2 = A * U[f + 1] + B * U[f + 3] + G * U[f + 5]; u -= Math.floor(u); v2 -= Math.floor(v2); const p = (Math.min(tx.h - 1, (v2 * tx.h) | 0) * tx.w + Math.min(tx.w - 1, (u * tx.w) | 0)) * 4; if (tx.d[p + 3] < 100) continue; r *= LIN[tx.d[p]]; g *= LIN[tx.d[p + 1]]; e *= LIN[tx.d[p + 2]]; }
        zb[i] = iw; const p = i * 4;
        px[p] = SRGB[Math.min(4096, (r * l * 4096) | 0)]; px[p + 1] = SRGB[Math.min(4096, (g * l * 4096) | 0)]; px[p + 2] = SRGB[Math.min(4096, (e * l * 4096) | 0)]; px[p + 3] = 255;
      }
    }
  }
  return im;
}
/** Ảnh PNG cho khung w×h (px): nét gấp đôi, vẽ to rồi thu lại cho mép mịn */
export function modelPng(m: Mesh, v: View, w: number, h: number): string {
  const k = Math.min(2, 1400 / Math.max(w, h)), W = Math.max(8, Math.round(w * k)), H = Math.max(8, Math.round(h * k)), a = document.createElement('canvas'), b = document.createElement('canvas');
  a.width = W * 2; a.height = H * 2; a.getContext('2d')!.putImageData(renderModel(m, v, W * 2, H * 2), 0, 0);
  b.width = W; b.height = H; const g = b.getContext('2d')!; g.imageSmoothingQuality = 'high'; g.drawImage(a, 0, 0, W, H); return b.toDataURL('image/png');
}
