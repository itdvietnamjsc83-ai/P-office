/* Hộp thoại Sparkline như Excel cho Windows: Tạo Sparkline / Sửa Sparkline (vị trí và dữ liệu nhóm) / Sửa dữ liệu Sparkline (một
   sparkline), Thiết đặt ô ẩn và ô trống, Thiết đặt trục dọc của Sparkline (giá trị tùy chỉnh). */
import { useEffect, useState } from 'react';
import { Dialog } from '../../shell/ui';
import { PickBar, RefInput, refFromSel, type Pick } from './cf-dialogs';
import type { SparkGroup } from './sparkline';

export function SparkDialog(p: {
  mode: 'create' | 'group' | 'single'; data: string; loc: string; sel: string; err?: string;
  onClose: () => void; onOk: (data: string, loc: string) => void;
}) {
  const [data, setData] = useState(p.data);
  const [loc, setLoc] = useState(p.loc);
  const [pick, setPick] = useState<Pick>(null);
  useEffect(() => { if (pick && p.sel !== pick.start) (pick.field === 'data' ? setData : setLoc)(refFromSel(p.sel).slice(1)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  if (pick) return <PickBar label={pick.field === 'data' ? 'Dải dữ liệu' : 'Dải vị trí'} value={pick.field === 'data' ? data : loc} onChange={pick.field === 'data' ? setData : setLoc} onDone={() => setPick(null)} />;
  const title = p.mode === 'create' ? 'Tạo Sparkline' : p.mode === 'group' ? 'Sửa Sparkline' : 'Sửa dữ liệu Sparkline';
  const ok = () => p.onOk(data.replace(/^=/, '').trim(), loc.replace(/^=/, '').trim());
  return (
    <Dialog title={title} width={420} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        <fieldset className="radio-col">
          <legend>{p.mode === 'single' ? `Chọn dữ liệu nguồn cho sparkline ở ${p.loc}` : 'Chọn dữ liệu bạn muốn'}</legend>
          <label className="row gap">Dải dữ liệu:<span style={{ marginLeft: 'auto' }}><RefInput label="Dải dữ liệu" value={data} onChange={setData} autoFocus={p.mode !== 'create' || !p.data} width={220} onPick={() => setPick({ field: 'data', start: p.sel })} /></span></label>
        </fieldset>
        {p.mode !== 'single' && (
          <fieldset className="radio-col">
            <legend>Chọn nơi bạn muốn đặt sparkline</legend>
            <label className="row gap">Dải vị trí:<span style={{ marginLeft: 'auto' }}><RefInput label="Dải vị trí" value={loc} onChange={setLoc} autoFocus={p.mode === 'create' && !!p.data} width={220} onPick={() => setPick({ field: 'loc', start: p.sel })} /></span></label>
          </fieldset>
        )}
        {p.err && <div className="err-text" role="alert">{p.err}</div>}
      </div>
    </Dialog>
  );
}

/** Thiết đặt ô ẩn và ô trống */
export function SparkEmptyDialog(p: { g: SparkGroup; onClose: () => void; onOk: (empty: NonNullable<SparkGroup['empty']>, hidden: boolean) => void }) {
  const [empty, setEmpty] = useState(p.g.empty ?? 'gap');
  const [hidden, setHidden] = useState(!!p.g.hidden);
  return (
    <Dialog title="Thiết đặt ô ẩn và ô trống" width={380} onClose={p.onClose} footer={<><button className="btn primary" onClick={() => p.onOk(empty, hidden)}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg">
        <fieldset className="radio-col">
          <legend>Hiện ô trống dưới dạng</legend>
          <label className="chk"><input type="radio" name="spk-empty" checked={empty === 'gap'} onChange={() => setEmpty('gap')} />Khoảng trống</label>
          <label className="chk"><input type="radio" name="spk-empty" checked={empty === 'zero'} onChange={() => setEmpty('zero')} />Số không</label>
          <label className="chk"><input type="radio" name="spk-empty" checked={empty === 'span'} disabled={p.g.type !== 'line'} onChange={() => setEmpty('span')} />Nối các điểm dữ liệu bằng đường</label>
        </fieldset>
        <label className="chk"><input type="checkbox" checked={hidden} onChange={(e) => setHidden(e.target.checked)} />Hiện dữ liệu trong hàng và cột ẩn</label>
      </div>
    </Dialog>
  );
}

/** Thiết đặt trục dọc của Sparkline: giá trị nhỏ nhất / lớn nhất tùy chỉnh */
export function SparkAxisDialog(p: { which: 'min' | 'max'; value?: number; onClose: () => void; onOk: (v: number) => void }) {
  const [v, setV] = useState(String(p.value ?? 0).replace('.', ','));
  const [err, setErr] = useState('');
  const ok = () => { const n = Number(v.trim().replace(/\./g, '').replace(',', '.')); if (!v.trim() || Number.isNaN(n)) return setErr('Hãy nhập một số.'); p.onOk(n); };
  return (
    <Dialog title="Thiết đặt trục dọc của Sparkline" width={360} onClose={p.onClose} footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg">
        <label className="row gap">{p.which === 'min' ? 'Nhập giá trị nhỏ nhất cho trục dọc:' : 'Nhập giá trị lớn nhất cho trục dọc:'}
          <input autoFocus aria-label={p.which === 'min' ? 'Giá trị nhỏ nhất' : 'Giá trị lớn nhất'} value={v} style={{ width: 90 }} onChange={(e) => { setV(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
        </label>
        {err && <div className="err-text" role="alert">{err}</div>}
      </div>
    </Dialog>
  );
}
