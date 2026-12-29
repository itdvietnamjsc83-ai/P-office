/* Hộp Xác thực dữ liệu (Thiết đặt, Thông báo nhập, Cảnh báo lỗi) và hộp báo khi giá trị gõ vào không hợp lệ */
import { raw } from '../../i18n/raw';
import { useEffect, useState } from 'react';
import { Dialog } from '../../shell/ui';
import { PickBar, RefInput, refFromSel, type Pick } from './cf-dialogs';
import type { Rect, Valid } from './model';
import { limitText, limitValue, V_OPS, V_TYPES, type VType } from './valid';

type Rule = Omit<Valid, keyof Rect>;
const LIMITS: Partial<Record<VType, [string, string, string]>> = { whole: ['Tối thiểu', 'Tối đa', 'Giá trị'], decimal: ['Tối thiểu', 'Tối đa', 'Giá trị'], date: ['Ngày bắt đầu', 'Ngày kết thúc', 'Ngày'], time: ['Giờ bắt đầu', 'Giờ kết thúc', 'Giờ'], textLength: ['Tối thiểu', 'Tối đa', 'Độ dài'] };

export function ValidDialog(p: { init?: Valid; range: string; sel: string; onClose: () => void; onApply: (v: Rule | null) => void }) {
  const [tab, setTab] = useState<'set' | 'msg' | 'err'>('set');
  const i = p.init, t0: VType = i ? i.type ?? 'list' : 'none';
  const [type, setType] = useState<VType>(t0);
  const [op, setOp] = useState(i?.op ?? 'between');
  const [a, setA] = useState(t0 === 'list' ? (i && i.f1 && !i.f1.trim().startsWith('"') ? '=' + i.f1 : i?.list.join(', ') ?? '') : limitText(i?.f1, t0));
  const [b, setB] = useState(limitText(i?.f2, t0));
  const [blank, setBlank] = useState(i ? !!i.allowBlank : true);
  const [drop, setDrop] = useState(!i?.noDrop);
  const [showMsg, setShowMsg] = useState(!i?.noPrompt);
  const [pt, setPt] = useState(i?.promptTitle ?? ''), [pm, setPm] = useState(i?.prompt ?? '');
  const [showErr, setShowErr] = useState(!i?.noError);
  const [es, setEs] = useState<NonNullable<Valid['errorStyle']>>(i?.errorStyle ?? 'stop');
  const [et, setEt] = useState(i?.errorTitle ?? ''), [em, setEm] = useState(i?.error ?? '');
  const [err, setErr] = useState('');
  const [pick, setPick] = useState<Pick>(null);
  useEffect(() => { if (pick && p.sel !== pick.start) (pick.field === 'b' ? setB : setA)(refFromSel(p.sel)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  const two = op === 'between' || op === 'notBetween', L = LIMITS[type];
  const la = type === 'list' ? 'Nguồn' : type === 'custom' ? 'Công thức' : L ? (two ? L[0] : L[2]) : '';
  if (pick) return <PickBar label={pick.field === 'b' ? L?.[1] ?? '' : la} value={pick.field === 'b' ? b : a} onChange={pick.field === 'b' ? setB : setA} onDone={() => setPick(null)} />;
  const ok = () => {
    const base: Rule = { list: [], type, ...(blank ? { allowBlank: true } : {}), ...(showMsg ? {} : { noPrompt: true }), ...(showErr ? {} : { noError: true }), ...(es !== 'stop' ? { errorStyle: es } : {}), ...(pt ? { promptTitle: pt } : {}), ...(pm ? { prompt: pm } : {}), ...(et ? { errorTitle: et } : {}), ...(em ? { error: em } : {}) };
    if (type === 'none') return p.onApply(pt || pm ? base : null);
    if (type === 'list') {
      if (a.trim().startsWith('=')) return p.onApply({ ...base, f1: a.trim().slice(1), ...(drop ? {} : { noDrop: true }) });
      const list = a.split(/[,;]/).map((x) => x.trim()).filter(Boolean);
      if (!list.length) { setTab('set'); return setErr('Hãy nhập các mục, cách nhau bằng dấu phẩy, hoặc chọn vùng ô làm nguồn.'); }
      return p.onApply({ ...base, list, ...(drop ? {} : { noDrop: true }) });
    }
    if (type === 'custom') { if (!a.trim().startsWith('=') || a.trim().length < 2) { setTab('set'); return setErr('Hãy nhập công thức bắt đầu bằng dấu = và trả về TRUE hoặc FALSE.'); } return p.onApply({ ...base, f1: a.trim().slice(1) }); }
    const f1 = limitValue(a, type), f2 = two ? limitValue(b, type) : undefined;
    if (f1 === null || f2 === null) { setTab('set'); return setErr(`${f1 === null ? la : L![1]} phải là ${type === 'date' ? 'ngày (ví dụ 31/12/2026)' : type === 'time' ? 'giờ (ví dụ 17:30)' : 'số'}, ô hoặc công thức.`); }
    if (two && /^-?[\d.]+$/.test(f1) && /^-?[\d.]+$/.test(f2!) && +f1 > +f2!) { setTab('set'); return setErr(`${L![1]} phải lớn hơn hoặc bằng ${L![0]}.`); }
    p.onApply({ ...base, op, f1, ...(f2 !== undefined ? { f2 } : {}) });
  };
  const ref = (f: 'a' | 'b', label: string) => (
    <label className="field ref-field">{label}<RefInput label={label} value={f === 'a' ? a : b} onChange={(x) => { (f === 'a' ? setA : setB)(x); setErr(''); }} autoFocus={f === 'a'} onPick={() => setPick({ field: f, start: p.sel })} /></label>
  );
  return (
    <Dialog title="Xác thực dữ liệu" onClose={p.onClose} width={460} footer={<><button className="btn" style={{ marginRight: 'auto' }} onClick={() => p.onApply(null)}>Xóa tất cả</button><button className="btn" onClick={p.onClose}>Hủy</button><button className="btn primary" onClick={ok}>OK</button></>}>
      <div className="ps-tabs" role="tablist">{([['set', 'Thiết đặt'], ['msg', 'Thông báo nhập'], ['err', 'Cảnh báo lỗi']] as const).map(([k, l]) => <button key={k} role="tab" aria-selected={tab === k} className={tab === k ? 'on' : ''} onClick={() => setTab(k)}>{l}</button>)}</div>
      <div className="vd-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        {tab === 'set' && <>
          <label className="field">Cho phép<select aria-label="Cho phép" value={type} onChange={(e) => { const n = e.target.value as VType; if ((n === 'list') !== (type === 'list') || n === 'custom' || type === 'custom') { setA(n === 'custom' ? '=' : ''); setB(''); } setType(n); setErr(''); }}>{V_TYPES.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></label>
          {L && <label className="field">Dữ liệu<select aria-label="Dữ liệu" value={op} onChange={(e) => setOp(e.target.value)}>{V_OPS.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></label>}
          {type !== 'none' && ref('a', la)}
          {L && two && ref('b', L[1])}
          {type !== 'none' && <label className="check"><input type="checkbox" checked={blank} onChange={(e) => setBlank(e.target.checked)} /> Bỏ qua ô trống</label>}
          {type === 'list' && <label className="check"><input type="checkbox" checked={drop} onChange={(e) => setDrop(e.target.checked)} /> Danh sách thả xuống trong ô</label>}
          <div className="small">Áp dụng cho {p.range}.{type === 'list' ? ' Các mục cách nhau bằng dấu phẩy, hoặc chọn vùng ô có sẵn danh sách.' : ''}</div>
        </>}
        {tab === 'msg' && <>
          <label className="check"><input type="checkbox" checked={showMsg} onChange={(e) => setShowMsg(e.target.checked)} /> Hiện thông báo nhập khi chọn ô</label>
          <label className="field">Tiêu đề<input aria-label="Tiêu đề thông báo nhập" maxLength={32} value={pt} onChange={(e) => setPt(e.target.value)} disabled={!showMsg} /></label>
          <label className="field">Nội dung<textarea aria-label="Nội dung thông báo nhập" rows={3} maxLength={255} value={pm} onChange={(e) => setPm(e.target.value)} disabled={!showMsg} /></label>
        </>}
        {tab === 'err' && <>
          <label className="check"><input type="checkbox" checked={showErr} onChange={(e) => setShowErr(e.target.checked)} /> Hiện cảnh báo khi nhập dữ liệu không hợp lệ</label>
          <label className="field">Kiểu<select aria-label="Kiểu cảnh báo" value={es} onChange={(e) => setEs(e.target.value as typeof es)} disabled={!showErr}><option value="stop">Dừng: không cho nhập</option><option value="warning">Cảnh báo: hỏi lại trước khi nhập</option><option value="information">Thông tin: chỉ báo, vẫn cho nhập</option></select></label>
          <label className="field">Tiêu đề<input aria-label="Tiêu đề cảnh báo" maxLength={32} value={et} onChange={(e) => setEt(e.target.value)} disabled={!showErr} /></label>
          <label className="field">Nội dung<textarea aria-label="Nội dung cảnh báo" rows={3} maxLength={225} value={em} onChange={(e) => setEm(e.target.value)} disabled={!showErr} /></label>
        </>}
        {err && <div className="err-text" role="alert">{err}</div>}
      </div>
    </Dialog>
  );
}

export function ValidErrorDialog(p: { v: Valid; onRetry: () => void; onAccept: () => void; onCancel: () => void }) {
  const st = p.v.errorStyle ?? 'stop';
  return (
    <Dialog title={p.v.errorTitle || 'P.Office Sheet'} width={400} onClose={p.onCancel} footer={st === 'stop'
      ? <><button className="btn" onClick={p.onCancel}>Hủy</button><button className="btn primary" autoFocus onClick={p.onRetry}>Thử lại</button></>
      : st === 'warning' ? <><button className="btn" onClick={p.onCancel}>Hủy</button><button className="btn" onClick={p.onAccept}>Có</button><button className="btn primary" autoFocus onClick={p.onRetry}>Không</button></>
        : <><button className="btn" onClick={p.onCancel}>Hủy</button><button className="btn primary" autoFocus onClick={p.onAccept}>OK</button></>}>
      <div role="alert" style={{ whiteSpace: 'pre-wrap' }}>{raw(p.v.error) || 'Giá trị này không khớp với điều kiện xác thực dữ liệu đã đặt cho ô.'}</div>
      {st === 'warning' && <div>Tiếp tục?</div>}
    </Dialog>
  );
}
