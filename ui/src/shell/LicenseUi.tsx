/* Hộp nhập mã kích hoạt, dải thông báo chế độ xem, dòng tên người được cấp (kế hoạch Mục 7.12) */
import { raw } from '../i18n/raw';
import { useEffect, useState } from 'react';
import { KeyRound } from 'lucide-react';
import { activate, dateOf, openActivation, recheck, useLicense, whyLocked } from './license';
import { Dialog, notify } from './ui';

const inDays = (t: number) => Math.ceil((t - Date.now() / 1000) / 86400);
/** Trang chủ, bảng Thông tin phần mềm: bản này cấp cho ai, tới ngày nào */
export function LicenseLine() {
  const l = useLicense();
  if (!l.required) return null;
  const left = inDays(l.expires);
  return (
    <div className="lic-line">
      {l.state === 'ok'
        ? <span>Bản thử nghiệm cấp cho <b>{raw(l.name)}</b>, hạn {dateOf(l.expires)}{left <= 5 ? ` (còn ${left} ngày)` : ''}</span>
        : <span>Chế độ xem: chưa có giấy phép sửa tệp</span>}
      <button className="link-btn" onClick={openActivation}>{l.state === 'ok' ? 'Giấy phép…' : 'Nhập mã kích hoạt'}</button>
    </div>
  );
}

/** Dải dưới thanh lệnh: đang ở chế độ xem, hoặc giấy phép vừa hết khi đang sửa dở */
export function LicenseBanner() {
  const l = useLicense();
  if (!l.required || l.state === 'ok') return null;
  return (
    <div className="info-bar lic-bar" role="status">
      <KeyRound size={14} />
      {l.canWrite ? <span><b>Giấy phép không còn hiệu lực.</b> Lưu tệp đang sửa trước khi đóng P.Office. Lần mở sau chỉ xem được.</span>
        : <span><b>Chế độ xem.</b> {whyLocked(l)}</span>}
      <button className="btn sm" onClick={openActivation}>Nhập mã kích hoạt</button>
    </div>
  );
}

/** Tự thêm gạch nối theo nhóm 5 ký tự khi gõ hoặc dán mã */
export const formatCode = (s: string) => (s.toUpperCase().replace(/[^0-9A-Z]/g, '').slice(0, 20).match(/.{1,5}/g) ?? []).join('-');

export function LicenseHost() {
  const l = useLicense();
  const [on, setOn] = useState(false);
  const [code, setCode] = useState('');
  const [err, setErr] = useState('');
  const [busy, setBusy] = useState('');
  useEffect(() => { const f = () => { setErr(''); setOn(true); }; window.addEventListener('po-license', f); return () => window.removeEventListener('po-license', f); }, []);
  if (!on || !l.required) return null;
  const close = () => { setOn(false); setCode(''); };
  const run = async (what: string, job: () => Promise<string>) => {
    if (busy) return;
    setBusy(what); setErr('');
    try { const done = await job(); close(); notify(done); } catch (e) { setErr((e as Error).message); }
    setBusy('');
  };
  const submit = () => run('code', async () => { const r = await activate(code); return `Đã kích hoạt. Đang dùng ${r.devices}/${r.maxDevices} thiết bị.`; });
  const again = () => run('check', async () => { const m = await recheck(); if (m) throw new Error(m); return 'Giấy phép còn hiệu lực.'; });
  const ready = code.replace(/-/g, '').length === 20;
  return (
    <Dialog title="Giấy phép P.Office" width={460} onClose={close}
      footer={<>
        {l.token && <button className="btn" disabled={!!busy} onClick={() => void again()}>{busy === 'check' ? 'Đang kiểm tra…' : 'Kiểm tra lại'}</button>}
        <button className="btn" onClick={close}>Đóng</button>
        <button className="btn primary" disabled={!ready || !!busy} onClick={() => void submit()}>{busy === 'code' ? 'Đang kích hoạt…' : 'Kích hoạt'}</button>
      </>}>
      <form className="lic-form" onSubmit={(e) => { e.preventDefault(); if (ready) void submit(); }}>
        <p>{l.state === 'ok' ? <>Bản thử nghiệm cấp cho <b>{raw(l.name)}</b>, hạn {dateOf(l.expires)}.</> : whyLocked(l)}</p>
        <label>Mã kích hoạt
          <input aria-label="Mã kích hoạt" autoFocus spellCheck={false} autoComplete="off" autoCapitalize="characters" placeholder="XXXXX-XXXXX-XXXXX-XXXXX" value={code} onChange={(e) => { setCode(formatCode(e.target.value)); setErr(''); }} />
        </label>
        {err && err !== whyLocked(l) && <p className="lic-err" role="alert">{err}</p>}
        <p className="lic-note">Khi kích hoạt, P.Office gửi tên máy và mã thiết bị tới máy chủ cấp phép. Không gửi nội dung hay tên tệp.</p>
      </form>
    </Dialog>
  );
}
