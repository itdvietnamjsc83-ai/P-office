/* Chép/dán chữ TRONG hộp văn bản, hình có chữ. Khối trong hộp là <span data-b="p|h1|li|table…"> (wshape.ts) nên không đi được đường chép/dán của
   thân bài: chép sẽ lấy cả hộp (đoạn gần nhất là đoạn neo), dán nhiều đoạn sẽ tách đoạn neo của hộp. */
import { spanBlocks } from './wshape';

/** hộp chữ đang chứa nút n (null nếu ở thân bài) */
export const txOf = (n: Node | null) => ((n?.nodeType === 1 ? (n as Element) : n?.parentElement)?.closest<HTMLElement>('.wsh-tx') ?? null);
/** đoạn trong hộp chữ: p, đề mục, mục danh sách */
export const TX_PARA = ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'blockquote', 'pre'].map((t) => `[data-b="${t}"]`).join(', ');
const isPara = (e: Element) => e.matches(TX_PARA) && !e.querySelector('[data-b]');
const empty = (e: Element) => !(e.textContent ?? '').replace(/\u200b/g, '') && !e.querySelector('img, svg, .kobj, .eq, .chart, .tabst');

/** Dán HTML vào hộp chữ ở vùng chọn hiện tại. Một đoạn: chèn vào dòng đang đứng; nhiều đoạn: thành các đoạn của hộp */
export function pasteInTx(html: string, tx: HTMLElement): boolean {
  const s = window.getSelection(); if (!s?.rangeCount || !tx.contains(s.anchorNode)) return false;
  if (!s.isCollapsed) document.execCommand('delete');
  const tpl = document.createElement('template'); tpl.innerHTML = spanBlocks(html);
  // hộp văn bản, hình không lồng trong hộp văn bản; chú thích, nhận xét và dấu vết theo dõi không nằm trong hộp
  tpl.content.querySelectorAll('.wsh, .brk, .pg-gap, sup.fnref, meta, style, link, title').forEach((x) => x.remove());
  tpl.content.querySelectorAll('mark.cmt, [data-b="div"]').forEach((x) => x.replaceWith(...Array.from(x.childNodes)));
  const groups: HTMLElement[] = []; let run: HTMLElement | null = null;
  for (const n of Array.from(tpl.content.childNodes)) {
    if (n.nodeType === 8) continue;
    if (n.nodeType === 1 && (n as Element).hasAttribute('data-b')) { groups.push(n as HTMLElement); run = null; continue; }
    if (n.nodeType === 3 && !(n as Text).data.trim() && !run) { if (groups.length || n.nextSibling) continue; }
    if (!run) { run = document.createElement('span'); run.dataset.b = 'p'; groups.push(run); }
    run.append(n);
  }
  if (!groups.length) return true;
  const r = s.getRangeAt(0), at = (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)!;
  let cur = at.closest<HTMLElement>('[data-b]'); if (cur && !tx.contains(cur)) cur = null;
  if (!cur && at === tx) cur = (tx.childNodes[Math.min(r.startOffset, tx.childNodes.length - 1)] as HTMLElement | undefined) ?? null;
  const caretAfter = (n: Node) => { const e = document.createRange(); if (n.nodeType === 3) e.setStart(n, (n as Text).length); else e.setStartAfter(n); e.collapse(true); s.removeAllRanges(); s.addRange(e); };
  const put = (ns: Node[]) => { if (!ns.length) return; if (cur && empty(cur)) cur.querySelectorAll(':scope > br').forEach((b) => b.remove()); const g = s.getRangeAt(0), f = document.createDocumentFragment(); f.append(...ns); g.insertNode(f); caretAfter(ns[ns.length - 1]); };
  if (groups.length === 1 && isPara(groups[0])) { put(Array.from(groups[0].childNodes)); return true; }
  if (!cur || !isPara(cur)) { // chữ nằm thẳng trong ô bảng của hộp: nối các đoạn bằng xuống dòng
    const ns: Node[] = []; groups.forEach((g, i) => { if (i) ns.push(document.createElement('br')); ns.push(...(isPara(g) ? Array.from(g.childNodes) : [document.createTextNode(g.textContent ?? '')])); });
    put(ns); return true;
  }
  // tách đoạn đang đứng ở con trỏ, đặt các đoạn dán vào giữa
  const was = empty(cur), tail = document.createRange(); tail.setStart(r.startContainer, r.startOffset); tail.setEnd(cur, cur.childNodes.length);
  const rest = cur.cloneNode(false) as HTMLElement; rest.append(tail.extractContents());
  const li = cur.dataset.b === 'li', head = empty(cur);
  const asLi = (g: HTMLElement) => { if (!li) return [g]; if (isPara(g) && g.dataset.b !== 'li') { const x = cur!.cloneNode(false) as HTMLElement; x.append(...Array.from(g.childNodes)); return [x]; } return /^(ul|ol)$/.test(g.dataset.b ?? '') ? (Array.from(g.children) as HTMLElement[]) : [g]; };
  const list = groups.flatMap(asLi); let last: HTMLElement = cur;
  if (!head && isPara(list[0])) { cur.append(...Array.from(list.shift()!.childNodes)); }
  for (const g of list) { last.after(g); last = g; }
  if (head && list.length) cur.remove();
  if (was || empty(rest)) { if (!isPara(last) && !li) { rest.innerHTML = '<br>'; last.after(rest); last = rest; } } else if (isPara(last)) { const mark = last.lastChild; last.append(...Array.from(rest.childNodes)); if (mark) { caretAfter(mark); return true; } } else { last.after(rest); const e = document.createRange(); e.setStart(rest, 0); e.collapse(true); s.removeAllRanges(); s.addRange(e); return true; }
  if (last.lastChild && !(last.lastChild as Element).matches?.('br')) caretAfter(last.lastChild); else { const e = document.createRange(); e.setStart(last, 0); e.collapse(true); s.removeAllRanges(); s.addRange(e); }
  return true;
}
