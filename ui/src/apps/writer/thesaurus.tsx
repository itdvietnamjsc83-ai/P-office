/** Ngăn Từ đồng nghĩa: tra trong từ điển có sẵn (thes-vi.txt, tự soạn; mỗi dòng "loại;nghĩa;từ,từ…"), bấm một từ để tra tiếp. */
import { useEffect, useMemo, useState } from 'react';
import { X } from 'lucide-react';
import { raw, rawA } from '../../i18n/raw';

type Sense = { k: string; mean: string; words: string[] };
export type Thes = { all: Sense[]; idx: Map<string, Sense[]> };
const norm = (s: string) => s.normalize('NFC').toLowerCase().replace(/\s+/g, ' ').trim();
let dict: Thes | null = null;
export async function loadThes(): Promise<Thes> {
  if (dict) return dict;
  const all: Sense[] = (await import('./thes-vi.txt?raw')).default.split('\n').filter(Boolean).map((l) => { const [k, mean, w] = l.split(';'); return { k, mean, words: w.split(',').map(norm) }; });
  const idx = new Map<string, Sense[]>();
  for (const s of all) for (const w of s.words) idx.set(w, [...(idx.get(w) ?? []), s]);
  return (dict = { all, idx });
}
/** Các nghĩa của một từ; từ đang tra không lặp lại trong danh sách */
export const sensesOf = (d: Thes, q: string) => { const w = norm(q); return (d.idx.get(w) ?? []).map((s) => ({ ...s, words: s.words.filter((x) => x !== w) })).filter((s) => s.words.length); };
/** Từ điển không có đúng từ này → các từ có trong từ điển chứa nó, hoặc nằm trong nó */
export const nearOf = (d: Thes, q: string) => { const w = ` ${norm(q)} `; return w.trim() ? [...d.idx.keys()].filter((k) => ` ${k} `.includes(w) || w.includes(` ${k} `)).sort((a, b) => b.length - a.length).slice(0, 12) : []; };

const LET = /[\p{L}\p{M}\p{N}]/u;
/** Từ tại vị trí o của đoạn chữ: tiếng Việt nhiều âm tiết nên lấy cụm dài nhất (tối đa 4 âm tiết) có trong từ điển, không có thì một âm tiết */
export function wordAt(d: Thes, t: string, o: number): [number, number] | null {
  const syl = [...t.matchAll(/[\p{L}\p{M}\p{N}]+/gu)].map((m) => [m.index!, m.index! + m[0].length] as [number, number]);
  const i = syl.findIndex(([a, b]) => a <= o && o <= b); if (i < 0) return null;
  for (let n = 4; n > 1; n--) for (let s = Math.max(0, i - n + 1); s <= i && s + n <= syl.length; s++) {
    const a = syl[s][0], b = syl[s + n - 1][1]; if (d.idx.has(norm(t.slice(a, b))) && !/[^\p{L}\p{M}\p{N}\s]/u.test(t.slice(a, b))) return [a, b];
  }
  return syl[i];
}
/** Giữ kiểu viết hoa của từ bị thay: VIẾT HOA cả từ, Viết hoa chữ đầu */
export const likeCase = (w: string, old: string) => {
  const L = [...old].filter((c) => LET.test(c)).join(''); if (!L) return w;
  if (L.length > 1 && L === L.toUpperCase() && L !== L.toLowerCase()) return w.toUpperCase();
  return L[0] !== L[0].toLowerCase() ? w[0].toUpperCase() + w.slice(1) : w;
};

const KIND: Record<string, string> = { d: '(danh từ)', đ: '(động từ)', t: '(tính từ)', p: '(phó từ)', l: '(từ nối)' };
export function ThesPane(p: { word: string; n: number; onInsert: (w: string) => void; onCopy: (w: string) => void; onClose: () => void }) {
  const [q, setQ] = useState(p.word), [d, setD] = useState<Thes | null>(dict);
  useEffect(() => { setQ(p.word); }, [p.word, p.n]);
  useEffect(() => { void loadThes().then(setD); }, []);
  const list = useMemo(() => (d ? sensesOf(d, q) : []), [d, q]), near = useMemo(() => (d && !list.length ? nearOf(d, q) : []), [d, q, list]);
  const hold = (e: React.MouseEvent) => e.preventDefault(); // giữ con trỏ trong văn bản
  const row = (w: string) => (
    <div className="th-row" key={w}>
      <button className="th-w" title={rawA(w)} onMouseDown={hold} onClick={() => setQ(w)}>{raw(w)}</button>
      <button className="th-a" title="Thay từ đang chọn trong văn bản bằng từ này" onMouseDown={hold} onClick={() => p.onInsert(w)}>Chèn</button>
      <button className="th-a" title="Chép từ này vào bộ nhớ tạm" onMouseDown={hold} onClick={() => p.onCopy(w)}>Chép</button>
    </div>
  );
  return (
    <aside className="pane right thes-pane" aria-label="Từ đồng nghĩa">
      <div className="pane-h">Từ đồng nghĩa <button className="icon-btn" aria-label="Đóng ngăn Từ đồng nghĩa" title="Đóng ngăn Từ đồng nghĩa" onClick={p.onClose}><X size={14} /></button></div>
      <input className="input pane-search" value={q} placeholder="Gõ từ cần tra" aria-label="Từ cần tra" onChange={(e) => setQ(e.target.value)} />
      {list.map((s, i) => <section key={i}><div className="th-m"><b>{raw(s.mean)}</b> <span>{KIND[s.k]}</span></div>{s.words.map(row)}</section>)}
      {d && !!q.trim() && !list.length && <p className="th-n">Từ điển chưa có từ này.</p>}
      {!!near.length && <section><div className="th-m"><b>Từ có liên quan</b></div>{near.map(row)}</section>}
      <p className="th-n">Bấm một từ để tra tiếp từ đó. Từ điển có sẵn trong máy, không cần mạng.</p>
    </aside>
  );
}
