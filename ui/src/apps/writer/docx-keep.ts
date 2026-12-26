/* =====================================================================
   Giữ nguyên văn phần KHÔNG SỬA khi lưu lại tệp Word đã mở.
   HTML của Writer không chứa hết những gì document.xml có (độ rộng ô theo %,
   thuộc tính hàng/ô/đoạn ít dùng, phông chữ Á, ngôn ngữ, điều khiển nội dung…).
   Nếu lần lưu nào cũng dựng lại toàn bộ thì mỗi lần mở – lưu tệp lệch dần so
   với bản Word gốc. Cách làm:
   · docx-read đánh số thứ tự đoạn, bảng, hàng, ô của document.xml lên HTML
     (data-ox).
   · docx-write bọc XML dựng ra của từng phần trong dấu (mark) kèm khóa.
   · Lần lưu đầu dựng thử HTML lúc vừa đọc bằng chính bộ ghi (baseOf) → bảng
     mốc "khóa → chữ ký XML dựng ra".
   · Khi lưu, phần nào dựng ra giống hệt mốc nghĩa là người dùng không sửa →
     thay bằng XML gốc của Word; phần đã sửa giữ XML vừa dựng, nhưng thuộc tính
     đoạn/bảng/hàng/ô không đổi vẫn lấy nguyên bản gốc.
   ===================================================================== */

const O = '\u0001', M = '\u0002', E = '\u0003', XO = '\u0004', XE = '\u0005';
/** khóa: p<đoạn> hoặc p<đoạn>:<mảnh>/<số mảnh>, x (w:pPr), t (bảng), tp (tblPr), tg (tblGrid), r (hàng), rp (trPr), c (ô), cp (tcPr) */
export const mark = (key: string, xml: string) => `${O}${key}${M}${xml}${E}`;
/** phần thêm của P.Office không tính là sửa đoạn (dấu trang mục lục, sectPr không đổi): không vào chữ ký, chèn được vào XML gốc */
export const extra = (xml: string) => `${XO}${xml}${XE}`;
export const stripMarks = (s: string) => s.replace(/\u0001[^\u0002]*\u0002|[\u0003\u0004\u0005]/g, '');

type Node = { key: string; a: number; b: number; kids: Node[] };
function parse(s: string): Node {
  const root: Node = { key: '', a: 0, b: s.length, kids: [] };
  const st = [root];
  const re = /\u0001([^\u0002]*)\u0002|\u0003/g;
  for (let m = re.exec(s); m; m = re.exec(s)) {
    if (m[1] !== undefined) { const n: Node = { key: m[1], a: m.index + m[0].length, b: 0, kids: [] }; st[st.length - 1].kids.push(n); st.push(n); }
    else if (st.length > 1) st.pop()!.b = m.index;
  }
  return root;
}
/** chữ ký 53 bit (cyrb53) */
function hash(s: string): number {
  let a = 0xdeadbeef, b = 0x41c6ce57;
  for (let i = 0; i < s.length; i++) { const ch = s.charCodeAt(i); a = Math.imul(a ^ ch, 2654435761); b = Math.imul(b ^ ch, 1597334677); }
  a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909);
  b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909);
  return 4294967296 * (2097151 & b) + (a >>> 0);
}
/** bỏ những gì khác nhau giữa hai lần dựng mà không phải sửa của người dùng: số hiệu dấu trang/hình, phần thêm */
const norm = (s: string) => s.replace(/\u0004[^\u0005]*\u0005/g, '').replace(/(<w:(?:bookmark(?:Start|End)|ins|del|rPrChange|pPrChange)) w:id="\d+"/g, '$1').replace(/(<(?:wp:docPr|pic:cNvPr)) id="\d+"/g, '$1');
const sigOf = (s: string, n: Node) => hash(stripMarks(s.slice(n.a, n.b)));

export type BaseMap = Map<string, number>;
/** Bảng mốc từ XML dựng ra của HTML lúc vừa đọc */
export function baseOf(marked: string): BaseMap {
  const s = norm(marked), out: BaseMap = new Map();
  const walk = (n: Node) => { for (const k of n.kids) { if (!out.has(k.key)) out.set(k.key, sigOf(s, k)); walk(k); } };
  walk(parse(s));
  return out;
}

/** Vị trí các đoạn, bảng, hàng, ô trong document.xml gốc (theo thứ tự thẻ mở – cùng thứ tự docx-read đánh số) */
export class RawDoc {
  private pos: Record<string, [number, number][]> = { p: [], tbl: [], tr: [], tc: [] };
  /** đoạn đứng ngay sau mục lục, mang dấu kết thúc trường TOC (writer xác nhận mục lục còn ở trước) */
  tocEnd = new Set<number>();
  constructor(readonly xml: string, private relOk: (id: string) => boolean, private noteOk: boolean) {
    const re = /<(\/?)w:(p|tbl|tr|tc)(?=[\s>/])[^>]*?(\/?)>/g;
    const st: Record<string, number[]> = { p: [], tbl: [], tr: [], tc: [] };
    for (let m = re.exec(xml); m; m = re.exec(xml)) {
      const t = m[2], a = this.pos[t];
      if (m[1]) { const i = st[t].pop(); if (i !== undefined) a[i][1] = m.index + m[0].length; }
      else { a.push([m.index, m.index + m[0].length]); if (!m[3]) st[t].push(a.length - 1); }
    }
  }
  /** nguyên văn phần tử thứ i (p, tbl, tr, tc) */
  at(t: 'p' | 'tbl' | 'tr' | 'tc', i: number): string | undefined { const r = this.pos[t][i]; return r ? this.xml.slice(r[0], r[1]) : undefined; }
  /** phần tử con đầu tiên tên name ngay sau thẻ mở (bỏ qua các thẻ cho phép đứng trước) */
  private head(src: string | undefined, name: string, before = ''): string | undefined {
    if (src === undefined) return undefined;
    let i = src.indexOf('>') + 1;
    if (src[i - 2] === '/') return '';
    if (before) { const m = new RegExp(`^\\s*<w:${before}(?:\\s[^>]*)?(?:/>|>[\\s\\S]*?</w:${before}>)`).exec(src.slice(i, i + 4000)); if (m) i += m[0].length; }
    const o = new RegExp(`^\\s*<w:${name}(\\s[^>]*?)?(/?)>`).exec(src.slice(i, i + 400));
    if (!o) return '';
    if (o[2]) return o[0].trim();
    const e = src.indexOf(`</w:${name}>`, i);
    return e < 0 ? undefined : src.slice(i, e + name.length + 5).trim();
  }
  /** XML gốc của khóa; undefined = không dùng được nguyên văn (nhận xét, vùng di chuyển, trường dở dang, quan hệ đã bỏ…) */
  get(key: string): string | undefined {
    const m = /^(p|x|tp|tg|t|rp|r|cp|c)(\d+)$/.exec(key); if (!m) return undefined;
    const i = +m[2];
    switch (m[1]) {
      case 'p': return this.ok(this.at('p', i), true, this.tocEnd.has(i) ? 1 : 0);
      case 't': return this.ok(this.at('tbl', i));
      case 'r': return this.ok(this.at('tr', i));
      case 'c': return this.ok(this.at('tc', i));
      case 'x': return this.okPr(this.head(this.at('p', i), 'pPr'), 'pPrChange')?.replace(/<w:sectPr[\s\S]*?<\/w:sectPr>/, '');
      case 'tp': return this.okPr(this.head(this.at('tbl', i), 'tblPr'), 'tblPrChange');
      case 'tg': return this.okPr(this.head(this.at('tbl', i), 'tblGrid', 'tblPr'), 'tblGridChange');
      case 'rp': { const r = this.at('tr', i); const ex = this.head(r, 'tblPrEx'); return this.okPr(r === undefined || ex === undefined ? undefined : ex + (this.head(r, 'trPr', 'tblPrEx') ?? ''), 'trPrChange'); }
      default: return this.okPr(this.head(this.at('tc', i), 'tcPr'), 'tcPrChange');
    }
  }
  private okPr(x: string | undefined, chg: string) { return x === undefined || x.includes('<w:' + chg) || /<w:(moveFrom|moveTo|cellIns|cellDel|cellMerge)[\s/>]/.test(x) ? undefined : x; }
  private ok(x: string | undefined, para = false, ends = 0): string | undefined {
    if (x === undefined) return undefined;
    if (/<w:(moveFrom|moveTo|moveFromRangeStart|moveToRangeStart|commentRangeStart|commentRangeEnd|commentReference|permStart|permEnd)[\s/>]|<w:(?:tbl|tr|tc|sect|tblGrid|tblPrEx|numbering)\w*Change\b/.test(x)) return undefined;
    if (!this.noteOk && /<w:(footnote|endnote)Reference[\s/>]/.test(x)) return undefined;
    if (para || x.includes('<w:fldChar')) { if ((x.match(/w:fldCharType="begin"/g)?.length ?? 0) + ends !== (x.match(/w:fldCharType="end"/g)?.length ?? 0)) return undefined; }
    for (const r of x.matchAll(/\sr:(?:id|embed|link|pict|dm|lo|qs|cs)="([^"]+)"/g)) if (!this.relOk(r[1])) return undefined;
    return x;
  }
}

const PIECE = /^p(\d+):(\d+)\/(\d+)$/;
/** phần thêm (extra) trong một đoạn đã đánh dấu */
const extrasOf = (s: string, n: Node) => Array.from(s.slice(n.a, n.b).matchAll(/\u0004([^\u0005]*)\u0005/g), (m) => m[1]);
/** chèn phần thêm vào đoạn gốc: đầu dấu trang ngay sau w:pPr, cuối dấu trang ở cuối đoạn */
const addExtras = (p: string, xs: string[]): string => {
  const tail = xs.filter((x) => /^<w:bookmarkEnd/.test(x)).join(''), x = xs.filter((y) => !/^<w:(?:bookmarkEnd|sectPr)|^<w:r><w:fldChar w:fldCharType="end"/.test(y)).join(''); // sectPr, dấu kết thúc mục lục đã có sẵn trong đoạn gốc
  if (tail) p = p.endsWith('</w:p>') ? p.slice(0, -6) + tail + '</w:p>' : p.replace(/\s*\/>$/, `>${tail}</w:p>`);
  if (!x) return p;
  const o = /^<w:p(?:\s[^>]*?)?(\/?)>/.exec(p); if (!o) return p;
  if (o[1]) return `${o[0].slice(0, -2)}>${x}</w:p>`;
  const h = p.slice(o[0].length, o[0].length + 12), empty = /^\s*<w:pPr\s*\/>/.exec(h);
  const i = empty ? o[0].length + empty[0].length : /^\s*<w:pPr[\s>]/.test(h) ? pPrEnd(p) + 8 : o[0].length;
  return p.slice(0, i) + x + p.slice(i);
};
const isBr = (x: string) => /^<w:p><w:r><w:br w:type="page"\/><\/w:r><\/w:p>$/.test(x);
const sectOf = (x: string) => /^<w:p><w:pPr>(<w:sectPr[\s\S]*<\/w:sectPr>|<w:sectPr[^>]*\/>)<\/w:pPr><\/w:p>$/.exec(x)?.[1];
/** Ghép các mảnh của MỘT đoạn Word (chữ | ngắt trang | chữ | ngắt section) đã có mảnh bị sửa: Word để dấu ngắt ngay trong đoạn,
    ghi mỗi mảnh thành một đoạn thì mỗi lần lưu thêm dòng trống */
function joinPieces(xs: string[]): string {
  const out: string[] = [];
  let open = false; // đoạn trước còn nối được
  for (const x of xs) {
    const last = out[out.length - 1];
    if (open && isBr(x)) { out[out.length - 1] = last.replace(/<\/w:p>$/, '<w:r><w:br w:type="page"/></w:r></w:p>'); continue; }
    const sc = sectOf(x);
    if (open && sc) {
      const p = last; const e = /^<w:p(?:\s[^>]*)?><w:pPr>/.test(p) ? pPrEnd(p) : -1;
      out[out.length - 1] = e > 0 ? p.slice(0, e) + sc + p.slice(e) : p.replace(/^<w:p(\s[^>]*)?>/, (m) => `${m}<w:pPr>${sc}</w:pPr>`);
      open = false; continue;
    }
    if (open && /<w:br w:type="page"\/><\/w:r><\/w:p>$/.test(last) && /^<w:p[\s>]/.test(x)) {
      const body = (p: string) => { const o = /^<w:p(?:\s[^>]*)?>/.exec(p)![0].length; const e = /^<w:pPr>/.test(p.slice(o, o + 7)) ? pPrEnd(p) + 8 : o; return [p.slice(o, e), p.slice(e, -6)]; };
      const [pa] = body(last), [pb, rb] = body(x);
      if (pa === pb) { out[out.length - 1] = last.slice(0, -6) + rb + '</w:p>'; continue; }
    }
    if (!x) continue;
    out.push(x); open = /<\/w:p>$/.test(x) && !sc;
  }
  return out.join('');
}
/** vị trí </w:pPr> của chính đoạn (bỏ qua w:pPr lồng trong pPrChange) */
function pPrEnd(p: string): number {
  let d = 0; const re = /<w:pPr(?=[\s>])[^>]*?(\/?)>|<\/w:pPr>/g;
  for (let m = re.exec(p); m; m = re.exec(p)) { if (m[0][1] === '/') { if (--d === 0) return m.index; } else if (!m[1]) d++; }
  return -1;
}

/** Thân tài liệu sau khi thay phần không sửa bằng XML gốc */
const numIds = (x: string) => new Set(Array.from(x.matchAll(/<w:numId w:val="(\d+)"/g), (m) => m[1]));
/** đoạn/bảng có dấu theo dõi thay đổi: dùng XML gốc khi loại dấu nào có trong gốc cũng có trong bản dựng. Dấu bao phần không hiện (mã trường,
    dấu đoạn đổi định dạng…) thì Writer không giữ – để nguyên văn sẽ còn sót sau khi Chấp nhận/Từ chối tất cả */
const revOk = (rawX: string, gen: string) => ['ins', 'del', 'rPrChange', 'pPrChange'].every((k) => !new RegExp(`<w:${k}[\\s/>]`).test(rawX) || gen.includes(`<w:${k} `));
/** XML gốc còn dùng được về đánh số: mọi danh sách (numId) mà bản dựng hiện tại trỏ tới cũng là danh sách XML gốc trỏ tới. Đổi cách đánh số
    của kiểu/đề mục thì bản dựng trỏ sang danh sách mới, trong khi mốc (dựng cùng bối cảnh) vẫn trùng – XML gốc lúc đó trỏ danh sách cũ.
    Đoạn đánh số theo kiểu ở cấp dưới / sau chỗ Đánh số lại (numId tạm @@NST, @@NRG – chỉ biết sau khi ghi danh sách của kiểu): XML gốc
    dùng được khi kiểu của đoạn (và các kiểu nó dựa trên) không bị sửa từ lúc mở tệp – danh sách của kiểu vẫn là danh sách trong tệp */
const numOk = (rawX: string, gen: string, styleDirty?: (id: string) => boolean) => {
  if (!revOk(rawX, gen)) return false;
  if (gen.includes('@@NST') || gen.includes('@@NRG')) {
    const st = /<w:pStyle w:val="([^"]*)"/.exec(gen)?.[1];
    if (!styleDirty || st === undefined || styleDirty(st.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&'))) return false;
  }
  const b = numIds(gen); if (!b.size) return true;
  const a = numIds(rawX); if (!a.size) return true;
  for (const k of b) if (!a.has(k)) return false;
  return true;
};
export function resolveKeep(marked: string, base: BaseMap, raw: RawDoc, stat?: Record<string, [number, number]>, styleDirty?: (id: string) => boolean): string {
  const s = marked, ns = norm(marked);
  const ta = parse(s), tb = parse(ns);
  const used = new Set<string>();
  const same = (n: Node, nn: Node) => { const v = base.get(n.key); return v !== undefined && v === sigOf(ns, nn); };
  /** nguyên văn: mỗi phần gốc dùng một lần; bản sao (dán, tách đoạn) chỉ dùng khi không mang số hiệu riêng */
  const take = (key: string): string | undefined => {
    const x = raw.get(key); if (x === undefined) return undefined;
    if (/^(x|tp|tg|rp|cp)\d/.test(key)) return x;
    if (used.has(key)) return /<w:bookmarkStart|<w:drawing|<w:pict|<w:object|<w:sdt[\s>]|<w:footnoteReference/.test(x) ? undefined : x.replace(/ w14:(?:paraId|textId)="[^"]*"/g, '');
    used.add(key); return x;
  };
  const own = (n: Node, nn: Node): string => {
    if (stat && n.key) { const k = n.key.replace(/\d.*/, ''); (stat[k] ??= [0, 0])[1]++; }
    if (n.key && !PIECE.test(n.key) && same(n, nn) && numOk(raw.get(n.key) ?? '', ns.slice(nn.a, nn.b), styleDirty)) {
      const x = take(n.key);
      if (x !== undefined) { if (stat) stat[n.key.replace(/\d.*/, '')][0]++; return n.key[0] === 'p' ? addExtras(x, extrasOf(s, n)) : x; }
    }
    return inside(n, nn);
  };
  const inside = (n: Node, nn: Node): string => {
    let out = '', at = n.a;
    for (let i = 0; i < n.kids.length; i++) {
      const k = n.kids[i];
      out += s.slice(at, k.a - k.key.length - 2);
      const pc = PIECE.exec(k.key);
      if (pc && pc[2] === '0' || pc && i > 0) {
        // gom các mảnh liền nhau của cùng đoạn gốc
        const run = [i]; let want = +pc![2] + 1;
        while (run[run.length - 1] + 1 < n.kids.length) {
          const j = run[run.length - 1] + 1, q = PIECE.exec(n.kids[j].key);
          if (!q || q[1] !== pc![1] || (+q[2] !== want && +q[2] !== want - 1) || n.kids[j].a - n.kids[j].key.length - 2 !== n.kids[j - 1].b + 1) break;
          run.push(j); want = +q[2] + 1;
        }
        const all = run.length === +pc![3] && run.every((j, q) => +PIECE.exec(n.kids[j].key)![2] === q && same(n.kids[j], nn.kids[j]));
        const x = all && numOk(raw.get('p' + pc![1]) ?? '', run.map((j) => ns.slice(nn.kids[j].a, nn.kids[j].b)).join(''), styleDirty) ? take('p' + pc![1]) : undefined;
        if (x !== undefined) out += addExtras(x, run.flatMap((j) => extrasOf(s, n.kids[j])));
        else out += joinPieces(run.map((j) => inside(n.kids[j], nn.kids[j]).replace(/[\u0004\u0005]/g, '')));
        i = run[run.length - 1]; at = n.kids[i].b + 1; continue;
      }
      out += own(k, nn.kids[i]); at = k.b + 1;
    }
    return out + s.slice(at, n.b);
  };
  return inside(ta, tb).replace(/[\u0004\u0005]/g, '');
}

/** Dấu trang sau khi trộn XML gốc với phần dựng lại: đầu/cuối đủ đôi, số hiệu và tên không trùng (Word bỏ dấu trang trùng tên) */
export function fixBookmarks(x: string): string {
  const starts = new Map<string, number>(), ends = new Set<string>(), names = new Set<string>();
  const all = Array.from(x.matchAll(/<w:bookmark(Start|End)\b[^>]*?\/>/g));
  const id = (t: string) => /w:id="([^"]*)"/.exec(t)?.[1] ?? '';
  const drop = new Set<number>(), close = new Set<number>();
  const dead = new Set<string>();
  all.forEach((m, i) => {
    if (m[1] === 'Start') {
      const nm = /w:name="([^"]*)"/.exec(m[0])?.[1] ?? '';
      if (names.has(nm) || starts.has(id(m[0]))) { drop.add(i); dead.add(id(m[0])); return; }
      names.add(nm); starts.set(id(m[0]), i);
    } else if (!starts.has(id(m[0])) || ends.has(id(m[0]))) drop.add(i);
    else ends.add(id(m[0]));
  });
  for (const [k, i] of starts) if (!ends.has(k)) close.add(i);
  if (!drop.size && !close.size) return x;
  let i = 0;
  return x.replace(/<w:bookmark(Start|End)\b[^>]*?\/>/g, (t) => { const k = i++; return drop.has(k) ? '' : close.has(k) ? `${t}<w:bookmarkEnd w:id="${id(t)}"/>` : t; });
}

/** Thẻ gốc w:document: không gian tên của tệp Word + phần P.Office dùng; null khi tiền tố trỏ nơi khác (không trộn được XML gốc) */
export function docRoot(raw: string, decl: string): { open: string; lead: string } | null {
  const m = /<w:document\b[^>]*>/.exec(raw), b = /<w:body[\s>]/.exec(raw);
  if (!m || !b) return null;
  let open = m[0].slice(0, -1).trimEnd();
  for (const [t, p, u] of decl.matchAll(/xmlns:([\w-]+)="([^"]*)"/g)) {
    const own = new RegExp(`\\sxmlns:${p}="([^"]*)"`).exec(open)?.[1];
    if (own === undefined) open += ' ' + t; else if (own !== u) return null;
  }
  const ig = /mc:Ignorable="([^"]*)"/.exec(decl)?.[1] ?? '';
  const mine = /\smc:Ignorable="([^"]*)"/.exec(open);
  if (mine) open = open.replace(mine[0], ` mc:Ignorable="${[...new Set([...mine[1].split(/\s+/), ...ig.split(/\s+/)].filter(Boolean))].join(' ')}"`);
  else if (ig) open += ` mc:Ignorable="${ig}"`;
  return { open: open + '>', lead: raw.slice(m.index + m[0].length, b.index) };
}

/* ---------- mục lục ---------- */
const runsOf = (p: string) => Array.from(p.matchAll(/<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/g), (m) => ({ a: m.index, b: m.index + m[0].length, x: m[0] }));
const TEXT = /<w:t(?:\s[^>]*)?>[^<]*<\/w:t>|<w:t(?:\s[^>]*)?\/>|<w:tab\s*\/>/g;
/** Một dòng mục lục gốc của Word với chữ/số trang/đích mới (undefined = giữ nguyên); mã trường TOC bao ngoài (begin … separate, end) bỏ
    đi – tocXml đặt lại ở dòng đầu/cuối. null: dòng không theo dạng Word (chữ, tab, PAGEREF) */
export function tocRowXml(raw: string, o: { text?: string; page?: string; bm?: string }): string | null {
  const rs = runsOf(raw); if (!rs.length) return null;
  const kind = (x: string) => /<w:fldChar[^>]*w:fldCharType="(\w+)"/.exec(x)?.[1];
  const edit = new Map<number, string>();
  // mã trường mục lục: từ begin tới separate đầu tiên không phải PAGEREF/HYPERLINK
  let depth = 0; const drop = new Set<number>(); let pr = -1, prSep = -1, prEnd = -1; const open: { i: number; toc: boolean }[] = [];
  rs.forEach((r, i) => {
    const k = kind(r.x);
    if (k === 'begin') { depth++; open.push({ i, toc: false }); }
    if (/<w:instrText[^>]*>[^<]*\bTOC\b/.test(r.x) && open.length) open[open.length - 1].toc = true;
    if (/<w:instrText[^>]*>[^<]*\bPAGEREF\b/.test(r.x)) pr = i;
    if (k === 'separate') { const f = open[open.length - 1]; if (f?.toc) { for (let j = f.i; j <= i; j++) drop.add(j); } else if (pr >= 0 && prSep < 0) prSep = i; }
    if (k === 'end') { const f = open.pop(); if (!f || f.toc) drop.add(i); else if (prSep >= 0 && prEnd < 0) prEnd = i; }
  });
  // chữ của mục: các run trước tab cuối; số trang: sau tab cuối
  const isTx = (x: string) => /<w:t[\s>]|<w:tab\s*\/>/.test(x.replace(/<w:rPr>[\s\S]*?<\/w:rPr>/, ''));
  let tabAt = -1; rs.forEach((r, i) => { if (!drop.has(i) && /<w:tab\s*\/>/.test(r.x)) tabAt = i; });
  if (tabAt < 0) return null;
  const put = (list: number[], text: string) => {
    const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    // chữ không đổi → giữ nguyên các run gốc (lưu không sửa ra đúng XML của Word)
    const un = (t: string) => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
    const cur = list.map((i) => Array.from(rs[i].x.replace(/<w:rPr>[\s\S]*?<\/w:rPr>/, '').matchAll(TEXT), (m) => (/^<w:tab/.test(m[0]) ? '\t' : un(/>([^<]*)<\/w:t>$/.exec(m[0])?.[1] ?? ''))).join('')).join('');
    if (cur === text) return;
    const body = text.split('\t').map((t, k) => (k ? '<w:tab/>' : '') + (t ? `<w:t xml:space="preserve">${esc(t)}</w:t>` : '')).join('');
    list.forEach((i, k) => { let done = k > 0; const x = rs[i].x.replace(TEXT, () => { if (done) return ''; done = true; return body; }); edit.set(i, x); });
  };
  const before = rs.map((_r, i) => i).filter((i) => !drop.has(i) && i < tabAt && isTx(rs[i].x));
  const own = /<w:t[\s>]/.test(rs[tabAt].x) ? rs[tabAt].x : ''; // tab và chữ/số trang chung một run
  const after = rs.map((_r, i) => i).filter((i) => !drop.has(i) && i > tabAt && isTx(rs[i].x));
  if (o.text !== undefined) { if (!before.length) return null; put(before, o.text); }
  if (o.page !== undefined) {
    if (after.length) put(after, o.page);
    else if (own) { const t = own.lastIndexOf('<w:t'); edit.set(tabAt, own.slice(0, t) + own.slice(t).replace(/(<w:t(?:\s[^>]*)?>)[^<]*/, `$1${o.page}`)); }
    else return null;
  }
  let out = '', at = 0;
  rs.forEach((r, i) => { out += raw.slice(at, r.a) + (drop.has(i) ? '' : edit.get(i) ?? r.x); at = r.b; });
  out += raw.slice(at);
  if (o.bm) out = out.replace(/(<w:hyperlink[^>]*w:anchor=")[^"]*"/, `$1${o.bm}"`).replace(/(PAGEREF\s+)\S+/, `$1${o.bm}`);
  return out;
}
