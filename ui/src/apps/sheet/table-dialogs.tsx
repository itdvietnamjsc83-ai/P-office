/* Hộp thoại và hình mẫu của Bảng (Định dạng như bảng) theo Excel: Tạo bảng, Đổi kích thước bảng, Xóa trùng lặp,
   hình mẫu nhỏ của từng kiểu bảng trong thư viện. */
import { raw } from '../../i18n/raw';
import { useEffect, useState } from 'react';
import { Dialog } from '../../shell/ui';
import { addr, colName } from '../formula';
import type { Rect, TableDef, TsDef } from './model';
import { parseSqref } from './cf';
import { PickBar, RefInput, refFromSel, type Pick } from './cf-dialogs';
import { tableCellStyle } from './table-style';

/** "=$A$1:$D$9" của một vùng */
export const rectRef = (x: Rect) => refFromSel(`${x.r0},${x.c0},${x.r1},${x.c1}`);
/** chữ tham chiếu → một vùng (null nếu sai hoặc nhiều vùng) */
export function parseOneRect(s: string): Rect | null {
  const a = parseSqref(s.trim());
  return a && a.length === 1 ? a[0] : null;
}

/** Hình mẫu nhỏ của một kiểu bảng (thư viện Định dạng như bảng / Kiểu bảng): 5 cột × 5 hàng, vẽ đúng lớp kiểu như trên lưới */
export function TableThumb(p: { style: string; defs?: TsDef[]; opts?: Partial<TableDef>; theme?: string[]; w?: number; h?: number }) {
  const W = p.w ?? 61, H = p.h ?? 46, o = p.opts ?? {};
  const rows = 5 + (o.total ? 1 : 0), cols = 5;
  const t: TableDef = { r0: 0, c0: 0, r1: rows - 1, c1: cols - 1, ...o, style: p.style };
  const cw = (W - 2) / cols, rh = (H - 2) / rows;
  const fills: JSX.Element[] = [], lines: JSX.Element[] = [];
  const edge = (css: string | undefined, x1: number, y1: number, x2: number, y2: number, k: string) => {
    if (!css) return;
    const m = /^(\d)px (\w+) (#[0-9a-fA-F]{6})/.exec(css);
    const w = m ? Math.min(2, +m[1]) : 1;
    lines.push(<line key={k} x1={x1} y1={y1} x2={x2} y2={y2} stroke={m ? m[3] : '#000'} strokeWidth={m?.[2] === 'double' ? 1.6 : w * 0.8} />);
  };
  for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) {
    const s = p.style ? tableCellStyle(t, r, c, p.theme, undefined, p.defs) : null;
    const x = 1 + c * cw, y = 1 + r * rh;
    if (s?.fill) fills.push(<rect key={`f${r}-${c}`} x={x} y={y} width={cw + 0.05} height={rh + 0.05} fill={s.fill} />);
    // gạch chữ giả trong ô: màu chữ của kiểu (tiêu đề đậm hơn)
    lines.push(<line key={`t${r}-${c}`} x1={x + cw * 0.22} y1={y + rh / 2} x2={x + cw * 0.78} y2={y + rh / 2} stroke={s?.color ?? '#3a3a3a'} strokeWidth={s?.b ? 1.5 : 1} />);
    edge(s?.bt, x, y, x + cw, y, `bt${r}-${c}`);
    edge(s?.bb, x, y + rh, x + cw, y + rh, `bb${r}-${c}`);
    edge(s?.bl, x, y, x, y + rh, `bl${r}-${c}`);
    edge(s?.br, x + cw, y, x + cw, y + rh, `br${r}-${c}`);
  }
  return (
    <svg className="ts-thumb" width={W} height={H} viewBox={`0 0 ${W} ${H}`} aria-hidden>
      <rect x={0.5} y={0.5} width={W - 1} height={H - 1} fill="#fff" stroke={p.style ? 'none' : '#d0d0d0'} />
      {!p.style && Array.from({ length: cols - 1 }, (_, i) => <line key={'gv' + i} x1={1 + (i + 1) * cw} y1={1} x2={1 + (i + 1) * cw} y2={H - 1} stroke="#e2e2e2" />)}
      {!p.style && Array.from({ length: rows - 1 }, (_, i) => <line key={'gh' + i} x1={1} y1={1 + (i + 1) * rh} x2={W - 1} y2={1 + (i + 1) * rh} stroke="#e2e2e2" />)}
      {fills}
      {lines}
    </svg>
  );
}

/** Tạo bảng (Excel: Create Table) – "Dữ liệu của bảng ở đâu?" + "Bảng có hàng tiêu đề" */
export function TableCreateDialog(p: { rect: Rect; header: boolean; sel: string; onClose: () => void; onApply: (x: Rect, header: boolean) => void }) {
  const [ref, setRef] = useState(rectRef(p.rect));
  const [head, setHead] = useState(p.header);
  const [pick, setPick] = useState<Pick>(null);
  const [err, setErr] = useState('');
  useEffect(() => { if (pick && p.sel !== pick.start) setRef(refFromSel(p.sel)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  if (pick) return <PickBar label="Tạo bảng" value={ref} onChange={setRef} onDone={() => setPick(null)} />;
  const ok = () => {
    const x = parseOneRect(ref);
    if (!x) return setErr('Tham chiếu không hợp lệ. Nhập một vùng, ví dụ =$A$1:$D$10.');
    p.onApply(x, head);
  };
  return (
    <Dialog title="Tạo bảng" width={340} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT' && (e.target as HTMLInputElement).type !== 'checkbox') { e.preventDefault(); ok(); } }}>
        <div>Dữ liệu của bảng ở đâu?</div>
        <RefInput label="Vùng dữ liệu của bảng" value={ref} onChange={(v) => { setRef(v); setErr(''); }} autoFocus width={250} onPick={() => setPick({ field: 'ref', start: p.sel })} />
        <label className="field inline"><input type="checkbox" checked={head} onChange={(e) => setHead(e.target.checked)} /> Bảng có hàng tiêu đề</label>
        {!head && <div className="muted small">Hàng tiêu đề “Cột1, Cột2…” sẽ được chèn phía trên dữ liệu.</div>}
        {err && <div className="err-text">{err}</div>}
      </div>
    </Dialog>
  );
}

/** Đổi kích thước bảng (Excel: Resize Table) – hàng tiêu đề giữ nguyên hàng, vùng mới phải chồng lên bảng cũ */
export function TableResizeDialog(p: { t: TableDef; sel: string; onClose: () => void; onApply: (x: Rect) => void }) {
  const [ref, setRef] = useState(rectRef(p.t));
  const [pick, setPick] = useState<Pick>(null);
  const [err, setErr] = useState('');
  useEffect(() => { if (pick && p.sel !== pick.start) setRef(refFromSel(p.sel)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  if (pick) return <PickBar label="Đổi kích thước bảng" value={ref} onChange={setRef} onDone={() => setPick(null)} />;
  const ok = () => {
    const x = parseOneRect(ref);
    if (!x) return setErr('Tham chiếu không hợp lệ.');
    if (x.r0 !== p.t.r0) return setErr('Hàng tiêu đề phải giữ nguyên hàng cũ.');
    if (x.c1 < p.t.c0 || x.c0 > p.t.c1 || x.r1 < p.t.r0) return setErr('Vùng mới phải chồng lên vùng bảng cũ.');
    if (x.r1 - x.r0 < (p.t.noHeader ? 0 : 1) + (p.t.total ? 1 : 0)) return setErr('Bảng phải có ít nhất một hàng dữ liệu.');
    p.onApply(x);
  };
  return (
    <Dialog title="Đổi kích thước bảng" width={360} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        <div>Chọn vùng dữ liệu mới cho bảng:</div>
        <RefInput label="Vùng mới của bảng" value={ref} onChange={(v) => { setRef(v); setErr(''); }} autoFocus width={260} onPick={() => setPick({ field: 'ref', start: p.sel })} />
        <div className="muted small">Lưu ý: hàng tiêu đề phải ở nguyên hàng cũ và vùng bảng mới phải chồng lên vùng bảng cũ.</div>
        {err && <div className="err-text">{err}</div>}
      </div>
    </Dialog>
  );
}

/** Xóa trùng lặp (Excel: Remove Duplicates) – chọn các cột để so; "Dữ liệu có tiêu đề" */
export function DedupDialog(p: { rect: Rect; header: boolean; fixedHeader?: boolean; headOf: (c: number) => string; onClose: () => void; onApply: (cols: number[], header: boolean) => void }) {
  const n = p.rect.c1 - p.rect.c0 + 1;
  const [head, setHead] = useState(p.header);
  const [on, setOn] = useState<boolean[]>(() => Array(n).fill(true));
  const name = (k: number) => (head ? p.headOf(p.rect.c0 + k) || `Cột ${colName(p.rect.c0 + k)}` : `Cột ${colName(p.rect.c0 + k)}`);
  return (
    <Dialog title="Xóa trùng lặp" width={420} onClose={p.onClose}
      footer={<><button className="btn primary" disabled={!on.some(Boolean)} onClick={() => p.onApply(on.flatMap((v, k) => (v ? [p.rect.c0 + k] : [])), head)}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg">
        <div>Để xóa các hàng trùng lặp, chọn một hoặc nhiều cột có chứa giá trị trùng lặp ({addr(p.rect.r0, p.rect.c0)}:{addr(p.rect.r1, p.rect.c1)}).</div>
        <div className="row gap">
          <button className="btn" onClick={() => setOn(Array(n).fill(true))}>Chọn tất cả</button>
          <button className="btn" onClick={() => setOn(Array(n).fill(false))}>Bỏ chọn tất cả</button>
          <label className="field inline" style={{ marginLeft: 'auto' }}><input type="checkbox" checked={head} disabled={p.fixedHeader} onChange={(e) => setHead(e.target.checked)} /> Dữ liệu có tiêu đề</label>
        </div>
        <div className="dedup-cols" role="group" aria-label="Các cột">
          {on.map((v, k) => <label key={k} className="field inline"><input type="checkbox" checked={v} onChange={(e) => setOn((o) => o.map((x, j) => (j === k ? e.target.checked : x)))} /> {raw(name(k))}</label>)}
        </div>
      </div>
    </Dialog>
  );
}
