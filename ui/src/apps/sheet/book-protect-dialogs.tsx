/* Bảo vệ sổ làm việc (cấu trúc) và Cho phép sửa vùng – như Excel cho Windows (Xem lại › Bảo vệ) */
import { raw } from '../../i18n/raw';
import { useEffect, useState } from 'react';
import { Dialog } from '../../shell/ui';
import { checkPassword, hashPassword, type EditRange } from './protect';
import { PickBar, RefInput, refFromSel, type Pick } from './cf-dialogs';
import { parseSqref } from './cf';
import { addr } from '../formula';
import type { Rect } from './model';

/* ---------- Bảo vệ sổ làm việc: Cấu trúc; Cửa sổ chỉ có ở Excel cũ nên mờ ---------- */
export function ProtectBookDialog(p: { onClose: () => void; onApply: (pw: string) => void }) {
  const [pw, setPw] = useState('');
  const [pw2, setPw2] = useState('');
  const [err, setErr] = useState('');
  const ok = () => { if (pw !== pw2) { setErr('Mật khẩu nhập lại không giống. Hãy nhập lại.'); return; } p.onApply(pw); };
  return (
    <Dialog title="Bảo vệ cấu trúc và cửa sổ" width={360} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <label className="field">Mật khẩu (có thể để trống)
        <input type="password" autoFocus aria-label="Mật khẩu bảo vệ sổ" value={pw} onChange={(e) => { setPw(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>
      {pw && <label className="field">Nhập lại mật khẩu
        <input type="password" aria-label="Nhập lại mật khẩu" value={pw2} onChange={(e) => { setPw2(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>}
      {err && <div className="err-text" role="alert">{err}</div>}
      <div className="field">Bảo vệ sổ làm việc cho:</div>
      <label className="field inline"><input type="checkbox" checked readOnly />Cấu trúc (thêm, xóa, đổi tên, di chuyển, ẩn/hiện trang tính)</label>
      <label className="field inline muted"><input type="checkbox" disabled />Cửa sổ</label>
    </Dialog>
  );
}

/* ---------- Cho phép sửa vùng ---------- */
const abs = (r: number, c: number) => '$' + addr(r, c).replace(/(\d+)$/, '$$$1');
export const rectsText = (rs: Rect[]) => '=' + rs.map((x) => (x.r0 === x.r1 && x.c0 === x.c1 ? abs(x.r0, x.c0) : `${abs(x.r0, x.c0)}:${abs(x.r1, x.c1)}`)).join(',');

/** danh sách vùng; Mới…/Sửa…/Xóa; Bảo vệ trang tính… (áp dụng rồi mở hộp Bảo vệ trang tính như Excel) */
export function AllowRangesDialog(p: { ranges: EditRange[]; sel: string; onClose: () => void; onApply: (rs: EditRange[], protect: boolean) => void }) {
  const [rs, setRs] = useState<EditRange[]>(p.ranges);
  const [cur, setCur] = useState(p.ranges.length ? 0 : -1);
  const [edit, setEdit] = useState<null | { i: number }>(null); // i = -1: vùng mới
  if (edit) return (
    <EditRangeDialog init={edit.i >= 0 ? rs[edit.i] : null} sel={p.sel} taken={rs.filter((_, k) => k !== edit.i).map((x) => x.title)} defTitle={`Vùng${rs.length + 1}`}
      onClose={() => setEdit(null)}
      onApply={(er) => { setRs((a) => (edit.i >= 0 ? a.map((x, k) => (k === edit.i ? er : x)) : [...a, er])); setCur(edit.i >= 0 ? edit.i : rs.length); setEdit(null); }} />
  );
  return (
    <Dialog title="Cho phép người dùng sửa vùng" width={480} onClose={p.onClose}
      footer={<><button className="btn" style={{ marginRight: 'auto' }} onClick={() => p.onApply(rs, true)}>Bảo vệ trang tính…</button><button className="btn primary" onClick={() => p.onApply(rs, false)}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="field">Vùng được mở khóa bằng mật khẩu khi trang tính được bảo vệ:</div>
      <div style={{ display: 'flex', gap: 8, alignItems: 'flex-start' }}>
        <div style={{ flex: 1, border: '1px solid var(--line)', borderRadius: 4, minHeight: 110, maxHeight: 180, overflow: 'auto' }}>
          <table className="er-list" role="grid" aria-label="Vùng cho phép sửa" style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12 }}>
            <thead><tr><th style={{ textAlign: 'left', padding: '3px 6px' }}>Tiêu đề</th><th style={{ textAlign: 'left', padding: '3px 6px' }}>Tham chiếu tới ô</th></tr></thead>
            <tbody>
              {rs.map((x, i) => (
                <tr key={i} aria-selected={i === cur} style={{ background: i === cur ? 'var(--soft)' : undefined, cursor: 'default' }} onClick={() => setCur(i)} onDoubleClick={() => setEdit({ i })}>
                  <td style={{ padding: '3px 6px' }}>{raw(x.title)}{x.hash || x.pw ? ' (có mật khẩu)' : ''}</td><td style={{ padding: '3px 6px' }}>{rectsText(x.refs)}</td>
                </tr>
              ))}
            </tbody>
          </table>
          {!rs.length && <div className="muted" style={{ padding: 6 }}>Chưa có vùng nào.</div>}
        </div>
        <div style={{ display: 'grid', gap: 6 }}>
          <button className="btn" onClick={() => setEdit({ i: -1 })}>Mới…</button>
          <button className="btn" disabled={cur < 0} onClick={() => setEdit({ i: cur })}>Sửa…</button>
          <button className="btn" disabled={cur < 0} onClick={() => { setRs((a) => a.filter((_, k) => k !== cur)); setCur((c) => Math.min(c, rs.length - 2)); }}>Xóa</button>
        </div>
      </div>
      <div className="muted" style={{ marginTop: 8 }}>Ô trong các vùng này sửa được khi trang tính được bảo vệ (vùng có mật khẩu thì hỏi mật khẩu một lần). Ô ngoài vùng theo trạng thái Khóa ô như thường.</div>
    </Dialog>
  );
}

export function EditRangeDialog(p: { init: EditRange | null; sel: string; taken: string[]; defTitle: string; onClose: () => void; onApply: (er: EditRange) => void }) {
  const [title, setTitle] = useState(p.init?.title ?? p.defTitle);
  const [ref, setRef] = useState(p.init ? rectsText(p.init.refs) : refFromSel(p.sel));
  const [pw, setPw] = useState('');
  const [pw2, setPw2] = useState('');
  const [keepPw, setKeepPw] = useState(!!(p.init?.hash || p.init?.pw));
  const [pick, setPick] = useState<Pick>(null);
  const [err, setErr] = useState('');
  useEffect(() => { if (pick && p.sel !== pick.start) setRef(refFromSel(p.sel)); }, [p.sel]); // eslint-disable-line react-hooks/exhaustive-deps
  if (pick) return <PickBar label="Tham chiếu tới ô" value={ref} onChange={setRef} onDone={() => setPick(null)} />;
  const ok = () => {
    const t = title.trim();
    if (!t) return setErr('Hãy nhập tiêu đề vùng.');
    if (p.taken.includes(t)) return setErr('Đã có vùng mang tiêu đề này.');
    const refs = parseSqref(ref.replace(/^=/, '').replace(/,/g, ' ').replace(/\$/g, ''));
    if (!refs?.length) return setErr('Tham chiếu không hợp lệ. Ví dụ: =$B$2:$D$10');
    if (pw && pw !== pw2) return setErr('Mật khẩu nhập lại không giống. Hãy nhập lại.');
    const er: EditRange = { title: t, refs };
    if (pw) er.hash = hashPassword(pw);
    else if (keepPw && p.init) { if (p.init.hash) er.hash = p.init.hash; if (p.init.pw) er.pw = p.init.pw; }
    p.onApply(er);
  };
  return (
    <Dialog title={p.init ? 'Sửa vùng' : 'Vùng mới'} width={380} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="tbl-dlg" onKeyDown={(e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); ok(); } }}>
        <label className="field">Tiêu đề<input aria-label="Tiêu đề vùng" autoFocus value={title} onChange={(e) => { setTitle(e.target.value); setErr(''); }} /></label>
        <div className="field">Tham chiếu tới ô<RefInput label="Tham chiếu tới ô" value={ref} onChange={(v) => { setRef(v); setErr(''); }} width={270} onPick={() => setPick({ field: 'ref', start: p.sel })} /></div>
        <label className="field">Mật khẩu vùng (có thể để trống){keepPw && <span className="muted"> – đang có mật khẩu, nhập mới để thay</span>}
          <input type="password" aria-label="Mật khẩu vùng" value={pw} onChange={(e) => { setPw(e.target.value); setErr(''); setKeepPw(false); }} />
        </label>
        {pw && <label className="field">Nhập lại mật khẩu<input type="password" aria-label="Nhập lại mật khẩu vùng" value={pw2} onChange={(e) => { setPw2(e.target.value); setErr(''); }} /></label>}
        {err && <div className="err-text" role="alert">{err}</div>}
      </div>
    </Dialog>
  );
}

/** Mở khóa vùng: ô đang sửa thuộc vùng có mật khẩu (Excel hỏi khi bắt đầu sửa ô) */
export function UnlockRangeDialog(p: { title: string; check: { hash?: EditRange['hash']; pw?: string }; onClose: () => void; onApply: () => void }) {
  const [pw, setPw] = useState('');
  const [err, setErr] = useState('');
  const ok = () => { if (checkPassword({ allow: [], hash: p.check.hash, pw: p.check.pw }, pw)) p.onApply(); else setErr('Mật khẩu bạn nhập không đúng. Hãy kiểm tra phím Caps Lock và chữ hoa, chữ thường.'); };
  return (
    <Dialog title="Mở khóa vùng" width={360} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <label className="field">Ô bạn đang muốn thay đổi thuộc vùng “{raw(p.title)}” được bảo vệ bằng mật khẩu. Nhập mật khẩu để thay đổi ô này:
        <input type="password" autoFocus aria-label="Mật khẩu mở khóa vùng" value={pw} onChange={(e) => { setPw(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>
      {err && <div className="err-text" role="alert">{err}</div>}
    </Dialog>
  );
}
