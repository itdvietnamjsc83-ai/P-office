/* Định dạng chữ trên trang chiếu như PowerPoint: thao tác trên mô hình Rich (đoạn văn → đoạn chữ),
   vị trí trong chữ = [chỉ số đoạn văn, số ký tự tính từ đầu đoạn] (xuống dòng mềm không tính ký tự). */
import type { Bullet, Para, Rich, Run } from './model';

export type TPos = [number, number];

/** danh sách cỡ chữ của PowerPoint (Tăng/Giảm cỡ chữ đi theo danh sách này) */
export const PPT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
export function stepSize(pt: number, dir: 1 | -1): number {
  const e = 0.01;
  if (dir > 0) {
    if (pt < 8 - e) return Math.floor(pt + 1);
    return PPT_SIZES.find((x) => x > pt + e) ?? Math.min(4000, (Math.floor(pt / 10 + e) + 1) * 10);
  }
  if (pt > 96 + e) return Math.max(96, (Math.ceil(pt / 10 - e) - 1) * 10);
  return [...PPT_SIZES].reverse().find((x) => x < pt - e) ?? Math.max(1, Math.ceil(pt - 1 - e));
}
/** cỡ chữ hiển thị gọn: 10,5 */
export const fmtSize = (pt: number) => String(Math.round(pt * 2) / 2).replace('.', ',');

const runLen = (x: Run) => (x.br ? 0 : x.t.length);
export const paraLen = (p: Para) => p.runs.reduce((n, x) => n + runLen(x), 0);
export const order = (a: TPos, f: TPos): [TPos, TPos] => (a[0] < f[0] || (a[0] === f[0] && a[1] <= f[1]) ? [a, f] : [f, a]);
export const allRange = (r: Rich): [TPos, TPos] => { const n = r.paras.length - 1; return [[0, 0], [Math.max(0, n), n >= 0 ? paraLen(r.paras[n]) : 0]]; };
export const collapsed = (a: TPos, f: TPos) => a[0] === f[0] && a[1] === f[1];

/** tách đoạn chữ tại vị trí off của đoạn văn; trả về danh sách mới và chỉ số đoạn chữ bắt đầu tại off */
function splitRuns(runs: Run[], off: number): [Run[], number] {
  let acc = 0;
  for (let i = 0; i < runs.length; i++) {
    const L = runLen(runs[i]);
    if (off === acc) return [runs, i];
    if (off < acc + L) {
      const x = runs[i], k = off - acc;
      if (x.fld) return [runs, k < L / 2 ? i : i + 1]; // trường (số trang, ngày) không tách
      return [[...runs.slice(0, i), { ...x, t: x.t.slice(0, k) }, { ...x, t: x.t.slice(k) }, ...runs.slice(i + 1)], i + 1];
    }
    acc += L;
  }
  return [runs, runs.length];
}
const styleKey = (x: Run) => [x.sz, x.b ? 1 : 0, x.i ? 1 : 0, x.u ? 1 : 0, x.strike ? 1 : 0, x.color, x.font, x.base ?? 0, x.raw ?? ''].join('|');
/** gộp các đoạn chữ liền nhau cùng định dạng */
function mergeRuns(runs: Run[]): Run[] {
  const out: Run[] = [];
  for (const x of runs) {
    const p = out[out.length - 1];
    if (p && !p.br && !x.br && !p.fld && !x.fld && styleKey(p) === styleKey(x)) out[out.length - 1] = { ...p, t: p.t + x.t };
    else if (x.br || x.fld || x.t) out.push(x);
  }
  return out;
}

/** áp fn cho mọi đoạn chữ trong vùng [a, f] (tách đoạn chữ ở hai đầu vùng) */
export function mapRuns(r: Rich, a: TPos, f: TPos, fn: (x: Run, p: Para) => Run): Rich {
  const [s, e] = order(a, f);
  const paras = r.paras.map((p, pi) => {
    if (pi < s[0] || pi > e[0]) return p;
    const from = pi === s[0] ? s[1] : 0, to = pi === e[0] ? e[1] : paraLen(p);
    if (from >= to) return p;
    let [runs, i0] = splitRuns(p.runs, from);
    let i1: number; [runs, i1] = splitRuns(runs, to);
    return { ...p, runs: mergeRuns(runs.map((x, i) => (i >= i0 && i < i1 && !x.br ? fn(x, p) : x))) };
  });
  return { ...r, paras };
}
/** các đoạn chữ có chữ nằm trong vùng (để biết Đậm/Nghiêng… đang bật hay tắt) */
export function runsIn(r: Rich, a: TPos, f: TPos): Run[] {
  const [s, e] = order(a, f);
  const out: Run[] = [];
  r.paras.forEach((p, pi) => {
    if (pi < s[0] || pi > e[0]) return;
    const from = pi === s[0] ? s[1] : 0, to = pi === e[0] ? e[1] : paraLen(p);
    let acc = 0;
    for (const x of p.runs) {
      const L = runLen(x);
      if (L && acc < to && acc + L > from) out.push(x);
      acc += L;
    }
  });
  return out;
}
/** đoạn chữ tại vị trí con trỏ (định dạng hiện hành) */
export function runAt(r: Rich, [pi, off]: TPos): Run | undefined {
  const p = r.paras[Math.min(pi, r.paras.length - 1)]; if (!p) return undefined;
  let acc = 0; let last: Run | undefined;
  for (const x of p.runs) { if (x.br) continue; const L = x.t.length; if (off > acc && off <= acc + L) return x; if (off === 0 && acc === 0) return x; acc += L; last = x; }
  return last ?? { t: '', sz: p.sz, color: p.color, font: p.font, b: p.b, i: p.i, u: p.u };
}
export function mapParas(r: Rich, a: TPos, f: TPos, fn: (p: Para, i: number) => Para): Rich {
  const [s, e] = order(a, f);
  return { ...r, paras: r.paras.map((p, i) => (i >= s[0] && i <= e[0] ? fn(p, i) : p)) };
}

const isWordChar = (c: string | undefined) => !!c && /[\p{L}\p{N}_'’]/u.test(c);
/** con trỏ nằm giữa một từ → cả từ (PowerPoint áp định dạng chữ cho cả từ khi không bôi đen) */
export function wordAt(r: Rich, [pi, off]: TPos): [TPos, TPos] | null {
  const p = r.paras[pi]; if (!p) return null;
  const brk = new Set<number>(); let s = '';
  for (const x of p.runs) { if (x.br) brk.add(s.length); else s += x.t; }
  if (brk.has(off) || !isWordChar(s[off - 1]) || !isWordChar(s[off])) return null;
  let a = off, b = off;
  while (a > 0 && isWordChar(s[a - 1]) && !brk.has(a)) a--;
  while (b < s.length && isWordChar(s[b])) { b++; if (brk.has(b)) break; }
  return [[pi, a], [pi, b]];
}

/* ---------- chữ thường (bản trình chiếu tạo trong P.Office) → Rich ---------- */
export type PlainBase = {
  sz: number; font: string; color: string; b?: boolean; i?: boolean; algn: Para['algn']; ptPx: number;
  anchor: Rich['anchor']; ins: Rich['ins']; lnPct?: number; bullets?: boolean; bRaw?: string; fit?: Rich['fit'];
};
/** dựng Rich từ chữ thường: "• " / "1. " đầu dòng thành dấu đầu dòng thật, "  – " thành cấp danh sách (như plainOf); cut[i] = số ký tự đã bỏ ở đầu dòng i */
export function richOfPlain(text: string, o: PlainBase): { rich: Rich; cut: number[] } {
  const ind = 27 * o.ptPx, step = 36 * o.ptPx;
  const cut: number[] = [];
  let prevNum = false;
  const paras = text.split('\n').map((line): Para => {
    let t = line, lvl = 0, bu: Bullet | null = null;
    if (o.bullets) {
      const lv = /^( {2,})– (.*)$/.exec(t);
      if (lv) { lvl = Math.min(8, Math.floor(lv[1].length / 2)); t = lv[2]; }
      const ch = /^(\s*)([•▪])\s(.*)$/.exec(t);
      const nu = /^(\s*)(\d+)([.)])\s(.*)$/.exec(t);
      if (ch) { lvl = Math.max(lvl, Math.min(8, Math.floor(ch[1].length / 2))); bu = { ch: '•', font: 'Arial' }; t = ch[3]; }
      else if (nu) { lvl = Math.max(lvl, Math.min(8, Math.floor(nu[1].length / 2))); const n = +nu[2]; bu = { auto: nu[3] === ')' ? 'arabicParenR' : 'arabicPeriod', ...(!prevNum && n !== 1 ? { start: n } : {}) }; t = nu[4]; }
    }
    prevNum = !!bu?.auto;
    cut.push(line.length - t.length);
    const run: Run = { t, sz: o.sz, font: o.font, color: o.color, ...(o.b ? { b: true } : {}), ...(o.i ? { i: true } : {}) };
    return {
      runs: t ? [run] : [], lvl, algn: o.algn, marL: lvl * step + (bu ? ind : 0), indent: bu ? -ind : 0, bu,
      sz: o.sz, color: o.color, font: o.font, ...(o.b ? { b: true } : {}), ...(o.i ? { i: true } : {}), ...(o.lnPct ? { lnView: o.lnPct } : {}),
    };
  });
  return { rich: { paras, anchor: o.anchor, ins: o.ins, wrap: true, ptPx: o.ptPx, fit: o.fit ?? 'text', ...(o.bRaw ? { bRaw: o.bRaw } : {}) }, cut };
}
/** Rich → chữ thường giữ ký hiệu đầu dòng (Đặt lại trang chiếu của bản trình chiếu P.Office) */
export function plainWithMarks(r: Rich): string {
  let n = 0;
  return r.paras.map((p) => {
    const t = p.runs.map((x) => (x.br ? '\n' : x.t)).join('');
    if (p.bu?.auto) n = n ? n + 1 : p.bu.start ?? 1; else n = 0;
    const mark = !p.bu ? '' : p.bu.auto ? `${n}${p.bu.auto.endsWith('ParenR') ? ')' : '.'} ` : '• ';
    return (p.lvl > 0 ? '  '.repeat(p.lvl) + (p.bu ? '' : '– ') : '') + mark + t;
  }).join('\n');
}

/* ---------- vị trí trong DOM ↔ vị trí trong mô hình ---------- */
/** khối đoạn của div.rt (giống cách richFromDom gom đoạn) */
function rtBlocks(el: HTMLElement): Node[][] {
  const blocks: { nodes: Node[]; el: boolean }[] = [];
  for (const n of Array.from(el.childNodes)) {
    if (n instanceof HTMLElement && (n.tagName === 'DIV' || n.tagName === 'P')) { blocks.push({ nodes: [n], el: true }); continue; }
    if (n instanceof HTMLElement && n.classList.contains('fx-badge')) continue;
    const tail = blocks[blocks.length - 1];
    if (tail && !tail.el) tail.nodes.push(n); else blocks.push({ nodes: [n], el: false });
  }
  return blocks.map((b) => b.nodes);
}
const clean = (s: string) => s.replace(/​/g, '');
function textBefore(nodes: Node[], node: Node, off: number): number | null {
  let n = 0;
  for (const x of nodes) {
    if (x === node || x.contains(node)) { const rg = document.createRange(); rg.setStart(x, 0); rg.setEnd(node, off); return n + clean(rg.toString()).length; }
    n += clean(x.textContent ?? '').length;
  }
  return null;
}
/** vị trí (nút, độ lệch) trong div.rt → [đoạn, ký tự] */
export function rtPos(el: HTMLElement, node: Node | null, off: number): TPos | null {
  if (!node || !el.contains(node)) return null;
  const blocks = rtBlocks(el);
  if (node === el) {
    const ch = el.childNodes[off];
    if (!ch) { const bi = blocks.length - 1; return bi < 0 ? [0, 0] : [bi, clean(blocks[bi].map((x) => x.textContent ?? '').join('')).length]; }
    const bi = blocks.findIndex((b) => b.includes(ch)); return [Math.max(0, bi), 0];
  }
  for (let bi = 0; bi < blocks.length; bi++) { const t = textBefore(blocks[bi], node, off); if (t !== null) return [bi, t]; }
  return null;
}
/** [đoạn, ký tự] → (nút, độ lệch) trong div.rt vừa vẽ lại */
export function rtPoint(el: HTMLElement, [pi, off]: TPos): [Node, number] {
  const ps = Array.from(el.children).filter((x) => x.classList.contains('rt-p'));
  const p = ps[Math.min(pi, ps.length - 1)]; if (!p) return [el, 0];
  const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  let acc = 0, last: Text | null = null;
  for (let t = w.nextNode() as Text | null; t; t = w.nextNode() as Text | null) { if (acc + t.data.length >= off) return [t, off - acc]; acc += t.data.length; last = t; }
  return last ? [last, last.data.length] : [p, 0];
}
/** chữ của khung chữ thường đang sửa (như innerText) kèm vị trí của các điểm cần tìm */
export function plainText(root: HTMLElement, pts: [Node | null, number][] = []): { text: string; at: number[] } {
  let out = '';
  const at = pts.map(() => -1);
  const mark = (n: Node, i: number) => pts.forEach(([pn, po], k) => { if (pn === n && po === i && at[k] < 0) at[k] = out.length; });
  const walk = (n: Node) => {
    if (n.nodeType === 3) {
      const d = (n as Text).data;
      pts.forEach(([pn, po], k) => { if (pn === n && at[k] < 0) at[k] = out.length + clean(d.slice(0, po)).length; });
      out += clean(d); return;
    }
    if (!(n instanceof HTMLElement) || n.classList.contains('fx-badge')) return;
    if (n.tagName === 'BR') { const par = n.parentElement; if (!(par && par !== root && par.lastChild === n && /^(DIV|P)$/.test(par.tagName))) out += '\n'; return; }
    if (n !== root && /^(DIV|P)$/.test(n.tagName) && out.length && !out.endsWith('\n')) out += '\n';
    n.childNodes.forEach((c, i) => { mark(n, i); walk(c); });
    mark(n, n.childNodes.length);
  };
  walk(root);
  return { text: out, at };
}
/** vị trí trong chuỗi → [dòng, cột] */
export const lineCol = (text: string, at: number): TPos => {
  const before = text.slice(0, Math.max(0, at));
  const line = before.split('\n').length - 1;
  return [line, before.length - (before.lastIndexOf('\n') + 1)];
};
