/* Hộp thoại Bảo vệ trang tính / Bỏ bảo vệ trang tính (như Excel; mật khẩu và nhập lại mật khẩu gom vào một hộp cho gọn)
   và Độ rộng chuẩn (Trang đầu › Định dạng › Độ rộng mặc định…). */
import { raw } from '../../i18n/raw';
import { useState } from 'react';
import { Dialog } from '../../shell/ui';
import { DEFAULT_ALLOW, PROT_ACTIONS, checkPassword, type ProtKey, type SheetProt } from './protect';

export function ProtectDialog(p: { name: string; onClose: () => void; onApply: (allow: ProtKey[], pw: string) => void }) {
  const [on, setOn] = useState(true);
  const [pw, setPw] = useState('');
  const [pw2, setPw2] = useState('');
  const [allow, setAllow] = useState<ProtKey[]>(DEFAULT_ALLOW);
  const [err, setErr] = useState('');
  const ok = () => {
    if (pw !== pw2) { setErr('Mật khẩu nhập lại không giống. Hãy nhập lại.'); return; }
    p.onApply(allow, pw);
  };
  const tick = (k: ProtKey, v: boolean) => setAllow((a) => {
    const s = new Set(a); if (v) s.add(k); else s.delete(k);
    // như Excel: bỏ "Chọn ô không khóa" thì cũng bỏ "Chọn ô đã khóa"; chọn "ô đã khóa" thì phải chọn được ô không khóa
    if (k === 'selectUnlockedCells' && !v) s.delete('selectLockedCells');
    if (k === 'selectLockedCells' && v) s.add('selectUnlockedCells');
    return PROT_ACTIONS.map((x) => x.k).filter((x) => s.has(x));
  });
  return (
    <Dialog title="Bảo vệ trang tính" width={400} onClose={p.onClose}
      footer={<><button className="btn primary" disabled={!on} onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <label className="field inline"><input type="checkbox" checked={on} onChange={(e) => setOn(e.target.checked)} />Bảo vệ trang tính “{raw(p.name)}” và nội dung của ô đã khóa</label>
      <label className="field">Mật khẩu để bỏ bảo vệ (có thể để trống)
        <input type="password" autoFocus aria-label="Mật khẩu bảo vệ" value={pw} onChange={(e) => { setPw(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>
      {pw && <label className="field">Nhập lại mật khẩu
        <input type="password" aria-label="Nhập lại mật khẩu" value={pw2} onChange={(e) => { setPw2(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>}
      {err && <div className="err-text" role="alert">{err}</div>}
      <div className="field">Cho phép mọi người dùng trang tính này:</div>
      <div className="dedup-cols prot-list">
        {PROT_ACTIONS.map((a) => <label key={a.k} className="field inline"><input type="checkbox" checked={allow.includes(a.k)} onChange={(e) => tick(a.k, e.target.checked)} />{a.label}</label>)}
      </div>
      <div className="muted">Ô đã khóa không sửa được khi trang được bảo vệ. Muốn để người dùng nhập liệu ở một số ô: chọn các ô đó, bấm Trang đầu › Định dạng › Khóa ô để bỏ khóa trước khi bảo vệ.</div>
    </Dialog>
  );
}

export function UnprotectDialog(p: { prot: SheetProt; title?: string; onClose: () => void; onApply: () => void }) {
  const [pw, setPw] = useState('');
  const [err, setErr] = useState('');
  const ok = () => { if (checkPassword(p.prot, pw)) p.onApply(); else setErr('Mật khẩu bạn nhập không đúng. Hãy kiểm tra phím Caps Lock và chữ hoa, chữ thường.'); };
  return (
    <Dialog title={p.title ?? 'Bỏ bảo vệ trang tính'} width={340} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <label className="field">Mật khẩu
        <input type="password" autoFocus aria-label="Mật khẩu bỏ bảo vệ" value={pw} onChange={(e) => { setPw(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>
      {err && <div className="err-text" role="alert">{err}</div>}
    </Dialog>
  );
}
