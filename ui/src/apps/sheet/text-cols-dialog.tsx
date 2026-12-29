/* Văn bản thành cột: tách theo ký tự phân cách (có dấu bao chuỗi) hoặc theo độ rộng cố định, chọn định dạng cho từng cột kết quả.
   Cột có mã bắt đầu bằng số 0 (điện thoại, mã số) được đặt sẵn định dạng Văn bản để không mất số 0. */
import { raw } from '../../i18n/raw';
import { useMemo, useState } from 'react';
import { Dialog } from '../../shell/ui';
import { parseEntry, type Entry } from './entry';

export type ColFmt = 'general' | 'text' | 'dmy' | 'mdy' | 'ymd' | 'skip';
const FMTS: [ColFmt, string][] = [['general', 'Chung'], ['text', 'Văn bản'], ['dmy', 'Ngày (ngày/tháng/năm)'], ['mdy', 'Ngày (tháng/ngày/năm)'], ['ymd', 'Ngày (năm/tháng/ngày)'], ['skip', 'Bỏ qua cột này']];

/** tách một dòng theo tập ký tự phân cách; phần nằm trong dấu bao chuỗi giữ nguyên dấu phân cách */
export function splitDelim(v: string, seps: string, quote: string, merge: boolean): string[] {
  const out: string[] = []; let cur = '', q = false, fresh = true;
  for (let i = 0; i < v.length; i++) {
    const ch = v[i];
    if (q) { if (ch === quote) { if (v[i + 1] === quote) { cur += ch; i++; } else q = false; } else cur += ch; continue; }
    if (quote && ch === quote && fresh) { q = true; fresh = false; continue; }
    if (seps.includes(ch)) { if (!(merge && fresh && out.length)) out.push(cur); cur = ''; fresh = true; continue; }
    cur += ch; fresh = false;
  }
  if (!(merge && fresh && out.length)) out.push(cur);
  return out;
}
export const splitFixed = (v: string, at: number[]): string[] => [0, ...at].map((x, i) => v.slice(x, at[i] ?? v.length));

/** phần chữ đã tách → nội dung ô theo định dạng cột */
export function convertPart(x0: string, f: ColFmt): Entry {
  const x = x0.trim(); if (!x) return { v: '' };
  if (f === 'text') return { v: /^[=+\-@']|^[\d.,]+%?$|^\d+[/:-]\d/.test(x) ? "'" + x : x };
  if (f === 'dmy' || f === 'mdy' || f === 'ymd') {
    const m = /^(\d{1,4})[/.\- ](\d{1,2})[/.\- ](\d{1,4})$/.exec(x) ?? (f === 'ymd' ? /^(\d{4})(\d{2})(\d{2})$/ : /^(\d{2})(\d{2})(\d{4})$/).exec(x);
    if (m) {
      const [a, b, c] = [+m[1], +m[2], +m[3]]; const [d, mo, y0] = f === 'dmy' ? [a, b, c] : f === 'mdy' ? [b, a, c] : [c, b, a];
      const y = y0 < 100 ? y0 + (y0 < 30 ? 2000 : 1900) : y0, t = new Date(Date.UTC(y, mo - 1, d));
      if (t.getUTCMonth() === mo - 1 && t.getUTCDate() === d) return { v: `${d}/${mo}/${y}` };
    }
    return { v: x }; // không phải ngày hợp lệ: để nguyên chữ
  }
  return parseEntry(x);
}

export function TextColsDialog(p: { values: string[]; onClose: () => void; onApply: (parts: (v: string) => string[], fmts: ColFmt[]) => void }) {
  const vals = useMemo(() => p.values.map((v) => (v.startsWith("'") ? v.slice(1) : v)), [p.values]);
  const guess = useMemo(() => { const s = vals.slice(0, 50).join('\n'), n = (x: string) => s.split(x).length; const best = ['\t', ';', ',', '|'].sort((a, b) => n(b) - n(a))[0]; return n(best) > 1 ? best : ','; }, [vals]);
  const [mode, setMode] = useState<'delim' | 'fixed'>('delim');
  const [d, setD] = useState({ tab: guess === '\t', semi: guess === ';', comma: guess === ',', space: false, other: guess === '|' ? '|' : '' });
  const [merge, setMerge] = useState(false);
  const [quote, setQuote] = useState('"');
  const [at, setAt] = useState('');
  const [picked, setPicked] = useState<Record<number, ColFmt>>({});
  const cuts = [...new Set(at.split(/[^\d]+/).map(Number).filter((x) => x > 0))].sort((x, y) => x - y);
  const seps = (d.tab ? '\t' : '') + (d.semi ? ';' : '') + (d.comma ? ',' : '') + (d.space ? ' ' : '') + d.other;
  const split = (v: string) => (mode === 'fixed' ? splitFixed(v, cuts) : seps ? splitDelim(v, seps, quote, merge) : [v]);
  const { n, zero } = useMemo(() => {
    let n = 1; const zero = new Set<number>();
    for (const v of vals) { const a = split(v); if (a.length > n) n = a.length; a.forEach((x, i) => { if (/^\s*0\d+\s*$/.test(x)) zero.add(i); }); }
    return { n, zero };
  }, [vals, mode, seps, quote, merge, at]); // eslint-disable-line react-hooks/exhaustive-deps
  const fmtOf = (i: number): ColFmt => picked[i] ?? (zero.has(i) ? 'text' : 'general');
  const rows = vals.slice(0, 6).map(split);
  const box = (k: 'tab' | 'semi' | 'comma' | 'space', l: string) => <label className="check"><input type="checkbox" checked={d[k]} onChange={(e) => setD({ ...d, [k]: e.target.checked })} /> {l}</label>;
  return (
    <Dialog title="Văn bản thành cột" onClose={p.onClose} width={640} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={() => p.onApply(split, Array.from({ length: n }, (_, i) => fmtOf(i)))}>Hoàn tất</button></>}>
      <div className="ttc-opts">
        <label className="check"><input type="radio" name="ttc-mode" checked={mode === 'delim'} onChange={() => setMode('delim')} /> Tách theo ký tự phân cách</label>
        <label className="check"><input type="radio" name="ttc-mode" checked={mode === 'fixed'} onChange={() => setMode('fixed')} /> Tách theo độ rộng cố định</label>
      </div>
      {mode === 'delim' ? <div className="ttc-opts">
        {box('tab', 'Tab')}{box('semi', 'Dấu chấm phẩy')}{box('comma', 'Dấu phẩy')}{box('space', 'Khoảng trắng')}
        <label className="check">Khác <input aria-label="Ký tự phân cách khác" value={d.other} maxLength={1} style={{ width: 32 }} onChange={(e) => setD({ ...d, other: e.target.value })} /></label>
        <label className="check"><input type="checkbox" checked={merge} onChange={(e) => setMerge(e.target.checked)} /> Coi nhiều dấu liền nhau là một</label>
        <label className="check">Dấu bao chuỗi <select aria-label="Dấu bao chuỗi" value={quote} onChange={(e) => setQuote(e.target.value)}><option value={'"'}>"</option><option value="'">'</option><option value="">Không có</option></select></label>
      </div> : <label className="field">Tách sau ký tự thứ (cách nhau bằng dấu phẩy, ví dụ 3, 8)<input aria-label="Vị trí tách" value={at} onChange={(e) => setAt(e.target.value)} /></label>}
      <div className="ttc-wrap"><table className="ttc-prev">
        <thead><tr>{Array.from({ length: n }, (_, i) => <th key={i}><select aria-label={`Định dạng cột ${i + 1}`} value={fmtOf(i)} onChange={(e) => setPicked({ ...picked, [i]: e.target.value as ColFmt })}>{FMTS.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></th>)}</tr></thead>
        <tbody>{rows.map((r, i) => <tr key={i}>{Array.from({ length: n }, (_, j) => <td key={j} className={fmtOf(j) === 'skip' ? 'skip' : ''}>{raw(r[j]?.trim()) ?? ''}</td>)}</tr>)}</tbody>
      </table></div>
    </Dialog>
  );
}
