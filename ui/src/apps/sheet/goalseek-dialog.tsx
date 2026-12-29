/* Hộp thoại Tìm mục tiêu (Goal Seek) và Trạng thái tìm mục tiêu – như Excel cho Windows */
import { raw } from '../../i18n/raw';
import { useEffect, useState } from 'react';
import { Dialog } from '../../shell/ui';
import { PickBar, RefInput, refFromSel, type Pick } from './cf-dialogs';

export function GoalSeekDialog(p: { init: string; sel: string; err?: string; onClose: () => void; onOk: (set: string, to: string, by: string) => void }) {
  const [set, setSet] = useState(p.init);
  const [to, setTo] = useState('');
  const [by, setBy] = useState('');
  const [pick, setPick] = useState<Pick>(null);
  useEffect(() => { if (pick && p.sel !== pick.start) (pick.field === 'set' ? setSet : setBy)(refFromSel(p.sel).slice(1)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  if (pick) return <PickBar label={pick.field === 'set' ? 'Đặt ô' : 'Bằng cách đổi ô'} value={pick.field === 'set' ? set : by} onChange={pick.field === 'set' ? setSet : setBy} onDone={() => setPick(null)} />;
  const ok = () => p.onOk(set, to, by);
  return (
    <Dialog title="Tìm mục tiêu" width={320} onClose={p.onClose} footer={<><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={ok}>OK</button></>}>
      <div className="tbl-dlg gs-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        <label className="row gap">Đặt ô:<span style={{ marginLeft: 'auto' }}><RefInput label="Đặt ô" value={set} onChange={setSet} autoFocus width={130} onPick={() => setPick({ field: 'set', start: p.sel })} /></span></label>
        <label className="row gap">Tới giá trị:<input aria-label="Tới giá trị" value={to} onChange={(e) => setTo(e.target.value)} style={{ marginLeft: 'auto', width: 156 }} /></label>
        <label className="row gap">Bằng cách đổi ô:<span style={{ marginLeft: 'auto' }}><RefInput label="Bằng cách đổi ô" value={by} onChange={setBy} width={130} onPick={() => setPick({ field: 'by', start: p.sel })} /></span></label>
        {p.err && <div className="err-text" role="alert">{p.err}</div>}
      </div>
    </Dialog>
  );
}

export function GoalSeekStatus(p: { cell: string; ok: boolean; target: string; current: string; onOk: () => void; onCancel: () => void }) {
  return (
    <Dialog title="Trạng thái tìm mục tiêu" width={340} onClose={p.onCancel} footer={<><button className="btn" onClick={p.onCancel}>Hủy</button><button className="btn primary" autoFocus onClick={p.onOk}>OK</button></>}>
      <div className="tbl-dlg" onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); p.onOk(); } }}>
        <div>Tìm mục tiêu với ô {p.cell} {p.ok ? 'đã tìm được lời giải.' : 'có thể chưa tìm được lời giải.'}</div>
        <div className="row gap">Giá trị đích:<b style={{ marginLeft: 'auto' }} data-k="target">{raw(p.target)}</b></div>
        <div className="row gap">Giá trị hiện tại:<b style={{ marginLeft: 'auto' }} data-k="current">{raw(p.current)}</b></div>
      </div>
    </Dialog>
  );
}
