/* Định dạng của SỐ/DẤU đầu đoạn như Word: theo dấu đoạn (w:pPr/w:rPr), rồi theo cấp danh sách (w:lvl/w:rPr) – không theo chữ trong đoạn.
   data-nmk = các thuộc tính số có riêng: b (đậm) i (nghiêng) z (cỡ) c (màu) u (gạch chân); giá trị ở --nmb, --nmi, --nmz, --nmc, --nmu
   (styles.css vẽ ::before). Khi lưu chỉ dùng data-mrpr (dấu đoạn), data-nmk tính lại lúc mở. */
import { coversBlock } from './painter';

const P = { b: 'font-weight', i: 'font-style', z: 'font-size', c: 'color', u: 'text-decoration-line' } as const;
type K = keyof typeof P;
const KS = Object.keys(P) as K[];
/** thứ tự phần tử trong w:rPr theo lược đồ OOXML (phần dùng tới và các phần tử có thể đứng quanh) */
const ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];

/** Thuộc tính và biến CSS cho số/dấu từ các giá trị đọc trong tệp */
export function numMarkOf(v: Partial<Record<K, string>>): { attr: string; css: Record<string, string> } | null {
  const ks = KS.filter((k) => v[k] !== undefined);
  return ks.length ? { attr: ks.join(' '), css: Object.fromEntries(ks.map((k) => ['--nm' + k, v[k]!])) } : null;
}
export function clearNumMark(el: HTMLElement) {
  if (el.dataset.nmk !== undefined) { delete el.dataset.nmk; for (const k of KS) el.style.removeProperty('--nm' + k); if (!el.getAttribute('style')) el.removeAttribute('style'); }
  if (el.dataset.mrpr) { const m = setMark(el.dataset.mrpr, ['b', 'bCs', 'i', 'iCs', 'sz', 'szCs', 'color', 'u'], ''); if (m) el.dataset.mrpr = m; else delete el.dataset.mrpr; }
}
/** thay các phần tử `names` trong XML của dấu đoạn bằng `xml` (đặt đúng thứ tự lược đồ) */
export function setMark(mrpr: string, names: string[], xml: string): string {
  const parts = mrpr.match(/<w\w*:(\w+)\b[^>]*?(?:\/>|>[\s\S]*?<\/w\w*:\1>)/g) ?? [];
  const nameOf = (s: string) => /^<\w+:(\w+)/.exec(s)![1], rank = (s: string) => { const i = ORDER.indexOf(nameOf(s)); return i < 0 ? 99 : i; };
  return [...parts.filter((s) => !(s.startsWith('<w:') && names.includes(nameOf(s)))), ...(xml.match(/<[^>]+\/>/g) ?? [])].map((s, i) => [rank(s), i, s] as const).sort((a, b) => a[0] - b[0] || a[1] - b[1]).map((x) => x[2]).join('');
}
const hex = (c: string) => { const m = /(\d+)\D+(\d+)\D+(\d+)/.exec(c); return m ? [1, 2, 3].map((i) => (+m[i]).toString(16).padStart(2, '0')).join('').toUpperCase() : '000000'; };
/** Vừa định dạng chữ trên vùng chọn: đoạn đánh số được chọn TRỌN thì dấu đoạn cũng nhận định dạng đó → số/dấu đổi theo chữ như Word */
export function syncNumMark(r: Range, props: string[]) {
  const ks = KS.filter((k) => props.some((p) => p === P[k] || (k === 'u' && p.startsWith('text-decoration'))));
  if (!ks.length) return;
  const n = r.commonAncestorContainer, e0 = n.nodeType === 1 ? (n as HTMLElement) : n.parentElement;
  const root = e0?.closest<HTMLElement>('li, [data-sn], [data-hn], [data-ps]') ?? e0; if (!root) return;
  const all = [root, ...Array.from(root.querySelectorAll<HTMLElement>('li, [data-sn], [data-hn], [data-ps]'))];
  const jobs: (() => void)[] = [];
  for (const b of all) {
    if (!r.intersectsNode(b)) continue;
    const c = getComputedStyle(b, '::before').content; if (!c || c === 'none' || c === 'normal') continue;
    const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); let t = tw.nextNode() as Text | null;
    while (t && (!t.data.trim() || t.parentElement!.closest('[contenteditable="false"]'))) t = tw.nextNode() as Text | null;
    if (!t || t.parentElement!.closest('li') !== b.closest('li') || !coversBlock(r, b)) continue;
    const cs = getComputedStyle(t.parentElement!), pt = Math.round(parseFloat(cs.fontSize) * 1.5) / 2;
    const v: Record<K, string> = { b: +cs.fontWeight >= 600 ? '700' : '400', i: cs.fontStyle === 'normal' ? 'normal' : 'italic', z: pt + 'pt', c: cs.color, u: underlined(t.parentElement!, b) ? 'underline' : 'none' };
    jobs.push(() => {
      const have = new Set((b.dataset.nmk ?? '').split(' ').filter(Boolean)); let m = b.dataset.mrpr ?? '';
      for (const k of ks) {
        have.add(k); b.style.setProperty('--nm' + k, v[k]);
        const on = (x: string, y: string) => `<w:${x}${y}/><w:${x}Cs${y}/>`;
        if (k === 'b') m = setMark(m, ['b', 'bCs'], on('b', v.b === '700' ? '' : ' w:val="0"'));
        else if (k === 'i') m = setMark(m, ['i', 'iCs'], on('i', v.i === 'italic' ? '' : ' w:val="0"'));
        else if (k === 'z') m = setMark(m, ['sz', 'szCs'], on('sz', ` w:val="${pt * 2}"`));
        else if (k === 'c') m = setMark(m, ['color'], `<w:color w:val="${hex(v.c)}"/>`);
        else m = setMark(m, ['u'], `<w:u w:val="${v.u === 'underline' ? 'single' : 'none'}"/>`);
      }
      b.dataset.nmk = KS.filter((k) => have.has(k)).join(' '); b.dataset.mrpr = m;
    });
  }
  jobs.forEach((j) => j());
}
function underlined(e: HTMLElement, stop: HTMLElement): boolean {
  for (let x: HTMLElement | null = e; x && x !== stop.parentElement; x = x.parentElement) if (getComputedStyle(x).textDecorationLine.includes('underline')) return true;
  return false;
}
