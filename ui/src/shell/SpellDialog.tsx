/* Hộp thoại Chính tả dùng chung cho Writer, Sheet, Slide.
   Ứng dụng cung cấp các đoạn văn bản (segments) và hàm thay thế; hộp thoại duyệt từng lỗi theo luật âm tiết tiếng Việt. */
import { raw } from '../i18n/raw';
import { useEffect, useMemo, useState } from 'react';
import { Dialog } from './ui';
import { findMisspellings, suggest, userDict, type Miss } from './spell';

export type SpellSegment = { id: string; text: string; label?: string };
export function SpellDialog(p: {
  segments: SpellSegment[];
  /** thay từ trong đoạn: trả về true nếu thay được */
  onReplace: (segId: string, m: Miss, to: string) => void;
  onClose: () => void;
  title?: string;
}) {
  const [dict, setDict] = useState<Set<string>>(() => userDict.get());
  const [ignored, setIgnored] = useState<Set<string>>(new Set());
  const [skip, setSkip] = useState<Set<string>>(new Set()); // "segId:start"
  const [replaced, setReplaced] = useState(0);
  const [custom, setCustom] = useState('');
  const items = useMemo(() => {
    const out: { seg: SpellSegment; m: Miss }[] = [];
    for (const seg of p.segments) for (const m of findMisspellings(seg.text, dict)) if (!ignored.has(m.word.toLowerCase()) && !skip.has(`${seg.id}:${m.start}`)) out.push({ seg, m });
    return out;
  }, [p.segments, dict, ignored, skip]);
  const cur = items[0];
  /** số lần mỗi từ xuất hiện trong tài liệu: gợi ý ưu tiên từ người viết đang dùng */
  const freq = useMemo(() => { const m = new Map<string, number>(); for (const s of p.segments) for (const w of s.text.toLowerCase().match(/\p{L}+/gu) ?? []) m.set(w, (m.get(w) ?? 0) + 1); return m; }, [p.segments]);
  const sugg = useMemo(() => (cur ? suggest(cur.m.word, 6, freq) : []), [cur?.m.word]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { setCustom(sugg[0] ?? ''); }, [sugg]);
  const replace = (to: string, all = false) => {
    if (!cur || !to) return;
    const targets = all ? items.filter((x) => x.m.word === cur.m.word) : [cur];
    // thay từ cuối về đầu trong cùng đoạn để không lệch chỉ số
    targets.sort((a, b) => (a.seg.id === b.seg.id ? b.m.start - a.m.start : 0)).forEach((t) => p.onReplace(t.seg.id, t.m, to));
    setReplaced((n) => n + targets.length);
    if (all) setIgnored((s) => new Set(s).add(cur.m.word.toLowerCase())); else setSkip((s) => new Set(s).add(`${cur.seg.id}:${cur.m.start}`));
  };
  const ctx = cur ? cur.seg.text.slice(Math.max(0, cur.m.start - 40), cur.m.end + 40) : '';
  return (
    <Dialog title={p.title ?? 'Chính tả'} width={560} onClose={p.onClose} footer={<button className="btn primary" onClick={p.onClose}>{cur ? 'Đóng' : 'Xong'}</button>}>
      {!cur ? (
        <p>Đã kiểm tra xong. {replaced ? `Đã sửa ${replaced} từ.` : 'Không tìm thấy từ sai theo luật âm tiết tiếng Việt.'}</p>
      ) : (
        <div className="spell">
          <div className="muted" style={{ marginBottom: 4 }}>Không có trong từ điển{cur.seg.label ? ` · ${cur.seg.label}` : ''} · còn {items.length} chỗ</div>
          <div className="spell-ctx">…{ctx.slice(0, Math.min(40, cur.m.start))}<mark>{raw(cur.m.word)}</mark>{ctx.slice(Math.min(40, cur.m.start) + cur.m.word.length)}…</div>
          <div className="spell-grid">
            <div>
              <label className="field">Gợi ý
                <select size={6} value={custom} onChange={(e) => setCustom(e.target.value)} onDoubleClick={() => replace(custom)}>
                  {sugg.map((s) => <option key={s} value={s}>{raw(s)}</option>)}
                  {!sugg.length && <option value="" disabled>(không có gợi ý)</option>}
                </select>
              </label>
              <label className="field">Thay bằng<input value={custom} onChange={(e) => setCustom(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && replace(custom)} /></label>
            </div>
            <div className="spell-btns">
              <button className="btn" onClick={() => setSkip((s) => new Set(s).add(`${cur.seg.id}:${cur.m.start}`))}>Bỏ qua</button>
              <button className="btn" onClick={() => setIgnored((s) => new Set(s).add(cur.m.word.toLowerCase()))}>Bỏ qua tất cả</button>
              <button className="btn" onClick={() => { userDict.add(cur.m.word); setDict(userDict.get()); }}>Thêm vào từ điển</button>
              <button className="btn primary" disabled={!custom} onClick={() => replace(custom)}>Thay</button>
              <button className="btn" disabled={!custom} onClick={() => replace(custom, true)}>Thay tất cả</button>
            </div>
          </div>
          <p className="muted" style={{ marginTop: 8 }}>Kiểm tra theo luật cấu tạo âm tiết tiếng Việt; từ viết hoa không dấu, viết tắt và từ có f/j/w/z được coi là tên riêng hoặc tiếng nước ngoài.</p>
        </div>
      )}
    </Dialog>
  );
}
