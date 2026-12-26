/* Hộp thoại Chuyển văn bản thành bảng / Chuyển bảng thành văn bản – bố cục như Word cho Windows */
import { useMemo, useState } from 'react';
import { Dialog } from '../../shell/ui';
import { cellsWithSep, detectCols, detectSep, rowCount, type FitKind, type Sep, type SepKind } from './convert-table';

export type TextToTableOpts = { sep: Sep; cols: number; fit: FitKind; colCm?: number };

function SepRadios(p: { name: string; value: Sep; onChange: (s: Sep) => void; kinds: [SepKind, string][] }) {
  return (
    <>
      {p.kinds.map(([k, l]) => (
        <label key={k} className="chk">
          <input type="radio" name={p.name} checked={p.value.kind === k} onChange={() => p.onChange({ kind: k, other: p.value.other })} />{l}
          {k === 'other' && (
            <input aria-label="Ký tự phân cách khác" value={p.value.other ?? '-'} maxLength={1} style={{ width: 34, marginLeft: 4 }}
              onFocus={() => p.onChange({ kind: 'other', other: p.value.other ?? '-' })}
              onChange={(e) => p.onChange({ kind: 'other', other: e.target.value })} />
          )}
        </label>
      ))}
    </>
  );
}

export function TextToTableDialog(p: { blocks: HTMLElement[]; onClose: () => void; onOk: (o: TextToTableOpts) => void }) {
  const [sep, setSep0] = useState<Sep>(() => ({ other: '-', ...detectSep(p.blocks) }));
  const [cols, setCols] = useState(() => detectCols(p.blocks, sep));
  const [fit, setFit] = useState<FitKind>('fixed');
  const [colW, setColW] = useState('Tự động');
  // đổi dấu phân cách thì Word dò lại số cột
  const setSep = (s: Sep) => { setSep0(s); if (s.kind !== 'other' || s.other) setCols(detectCols(p.blocks, s)); };
  const rows = useMemo(() => rowCount(p.blocks, sep, cols), [p.blocks, sep, cols]);
  const cm = parseFloat(colW.replace(',', '.'));
  const ok = () => p.onOk({ sep, cols: Math.max(1, Math.min(63, cols || 1)), fit, colCm: fit === 'fixed' && cm > 0 ? cm : undefined });
  return (
    <Dialog title="Chuyển văn bản thành bảng" onClose={p.onClose} width={380}
      footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={ok}>Đồng ý</button></>}>
      <div className="tbl-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        <fieldset className="radio-col">
          <legend>Kích thước bảng</legend>
          <label className="row gap">Số cột: <input aria-label="Số cột" type="number" min={1} max={63} value={cols} style={{ width: 70, marginLeft: 'auto' }} onChange={(e) => setCols(+e.target.value)} /></label>
          <label className="row gap">Số hàng: <input aria-label="Số hàng" type="number" value={rows} disabled style={{ width: 70, marginLeft: 'auto' }} readOnly /></label>
        </fieldset>
        <fieldset className="radio-col">
          <legend>Hành vi Tự khớp</legend>
          <label className="chk"><input type="radio" name="t2t-fit" checked={fit === 'fixed'} onChange={() => setFit('fixed')} />Độ rộng cột cố định:
            <input aria-label="Độ rộng cột" value={colW} disabled={fit !== 'fixed'} style={{ width: 80, marginLeft: 'auto' }} onChange={(e) => setColW(e.target.value)}
              onBlur={() => { const v = parseFloat(colW.replace(',', '.')); setColW(v > 0 ? `${String(v).replace('.', ',')} cm` : 'Tự động'); }} /></label>
          <label className="chk"><input type="radio" name="t2t-fit" checked={fit === 'contents'} onChange={() => setFit('contents')} />Tự khớp theo nội dung</label>
          <label className="chk"><input type="radio" name="t2t-fit" checked={fit === 'window'} onChange={() => setFit('window')} />Tự khớp theo cửa sổ</label>
        </fieldset>
        <fieldset className="radio-col" style={{ gridTemplateColumns: '1fr 1fr' }}>
          <legend>Tách chữ tại</legend>
          <SepRadios name="t2t-sep" value={sep} onChange={setSep} kinds={[['para', 'Đoạn văn'], ['comma', 'Dấu phẩy'], ['tab', 'Tab'], ['other', 'Khác:']]} />
        </fieldset>
      </div>
    </Dialog>
  );
}

export function TableToTextDialog(p: { table: HTMLTableElement; hasNested: boolean; onClose: () => void; onOk: (s: Sep, nested: boolean) => void }) {
  const [sep, setSep] = useState<Sep>({ kind: 'tab', other: '-' });
  const [nested, setNested] = useState(true);
  const ok = () => p.onOk(sep, nested);
  const clash = useMemo(() => cellsWithSep(p.table, sep), [p.table, sep]);
  return (
    <Dialog title="Chuyển bảng thành văn bản" onClose={p.onClose} width={320}
      footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={ok}>Đồng ý</button></>}>
      <div className="tbl-dlg">
        <fieldset className="radio-col">
          <legend>Tách chữ bằng</legend>
          <SepRadios name="t2x-sep" value={sep} onChange={setSep} kinds={[['para', 'Dấu đoạn'], ['tab', 'Tab'], ['comma', 'Dấu phẩy'], ['other', 'Khác:']]} />
          <label className="chk"><input type="checkbox" checked={nested} disabled={sep.kind !== 'para' || !p.hasNested} onChange={(e) => setNested(e.target.checked)} />Chuyển cả bảng lồng</label>
          {clash > 0 && <div className="err-text" role="alert">{clash} ô có sẵn ký tự này trong nội dung. Nếu sau này chuyển lại thành bảng, các ô đó sẽ bị tách thành nhiều cột.</div>}
        </fieldset>
      </div>
    </Dialog>
  );
}
