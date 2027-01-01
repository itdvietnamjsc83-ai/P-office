/* Giao diện bảo vệ tệp (Mục 7.11): hộp hỏi mật khẩu khi mở, Mã hóa bằng mật khẩu, Tùy chọn chung khi Lưu thành,
   chế độ Chỉ đọc. Dùng chung Writer / Sheet / Slide. */
import { raw } from '../i18n/raw';
import { useEffect, useRef, useState, type ReactNode } from 'react';
import { BookOpenCheck, ChevronDown, KeyRound, Lock } from 'lucide-react';
import { Dialog, askChoice, notify } from './ui';
import type { OpenedFile } from './files';
import { readCfb, isCfb } from '../apps/ooxml/cfb';
import { decryptOoxml, isEncryptedOoxml, WrongPassword } from '../apps/ooxml/office-crypto';
import { NO_PROT, checkModify, makeModify, readProt, sealFile, type FileProt, type ProtKind } from './fileprot';

export const DOC_WORD: Record<ProtKind, { doc: string; protect: string }> = {
  writer: { doc: 'tài liệu', protect: 'Bảo vệ tài liệu' },
  sheet: { doc: 'sổ làm việc', protect: 'Bảo vệ sổ làm việc' },
  slide: { doc: 'bản trình bày', protect: 'Bảo vệ bản trình bày' },
};
const WRONG = 'Mật khẩu bạn cung cấp không đúng. Hãy kiểm tra phím Caps Lock và chữ hoa, chữ thường.';
/** mật khẩu mặc định Excel dùng cho sổ chỉ bảo vệ cấu trúc: mở không cần hỏi */
const VELVET = 'VelvetSweatshop';

/* ---------- hộp hỏi mật khẩu (tự vẽ, chờ bằng Promise như askChoice) ---------- */
type Ask = { mode: 'open' | 'modify'; name: string; who?: string; msg?: string; err?: string; resolve: (r: string | null | { readOnly: true }) => void };
let showAsk: ((a: Ask | null) => void) | null = null;
export function askPassword(mode: Ask['mode'], name: string, err?: string, who?: string, msg?: string): Promise<string | null | { readOnly: true }> {
  return new Promise((resolve) => { if (!showAsk) { resolve(null); return; } showAsk({ mode, name, err, who, msg, resolve }); });
}
export function PasswordHost() {
  const [a, setA] = useState<Ask | null>(null);
  const [pw, setPw] = useState('');
  useEffect(() => { showAsk = (x) => { setPw(''); setA(x); }; return () => { showAsk = null; }; }, []);
  if (!a) return null;
  const done = (r: string | null | { readOnly: true }) => { setA(null); a.resolve(r); };
  return (
    <Dialog title="Mật khẩu" width={380} onClose={() => done(null)}
      footer={<>
        {a.mode === 'modify' && <button className="btn" onClick={() => done({ readOnly: true })}>Chỉ đọc</button>}
        <button className="btn primary" onClick={() => done(pw)}>OK</button>
        <button className="btn" onClick={() => done(null)}>Hủy</button>
      </>}>
      <div className="pw-ask">
        {a.mode === 'open'
          ? <p>{a.msg ?? 'Nhập mật khẩu để mở tệp'}<br /><b>{raw(a.name)}</b></p>
          : <p><b>{raw(a.name)}</b> được {a.who ? <b>{raw(a.who)}</b> : 'tác giả'} bảo vệ.<br />Nhập mật khẩu để có quyền ghi, hoặc mở chỉ đọc.</p>}
        <label className="field">Mật khẩu
          <input type="password" autoFocus aria-label={a.mode === 'open' ? 'Mật khẩu mở tệp' : 'Mật khẩu sửa tệp'} value={pw}
            onChange={(e) => setPw(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); done(pw); } }} />
        </label>
        {a.err && <div className="err-text" role="alert">{a.err}</div>}
      </div>
    </Dialog>
  );
}

/* ---------- Mã hóa bằng mật khẩu (Tệp › Thông tin › Bảo vệ …) ---------- */
export function EncryptDialog(p: { kind: ProtKind; has: boolean; onClose: () => void; onApply: (pw: string | null) => void }) {
  const [step, setStep] = useState<1 | 2>(1);
  const [pw, setPw] = useState(p.has ? '\u2022'.repeat(8) : '');
  const [touched, setTouched] = useState(false);
  const [pw2, setPw2] = useState('');
  const [err, setErr] = useState('');
  const ok = () => {
    if (step === 1) {
      if (!touched) { p.onClose(); return; }
      if (!pw) { p.onApply(null); return; } // xóa trống = gỡ mật khẩu như Office
      setStep(2); setErr(''); return;
    }
    if (pw2 !== pw) { setErr('Mật khẩu xác nhận không giống mật khẩu đã nhập.'); return; }
    p.onApply(pw);
  };
  const warn = <p className="muted">Thận trọng: nếu bạn quên hoặc mất mật khẩu thì không thể khôi phục được. Nên ghi danh sách mật khẩu và tên tệp tương ứng ở nơi an toàn. (Mật khẩu phân biệt chữ hoa, chữ thường.)</p>;
  return (
    <Dialog title={step === 1 ? `Mã hóa ${DOC_WORD[p.kind].doc}` : 'Xác nhận mật khẩu'} width={400} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      {step === 1 ? <>
        <p>Mã hóa nội dung của tệp này</p>
        <label className="field">Mật khẩu:
          <input type="password" autoFocus aria-label="Mật khẩu mã hóa" value={pw}
            onFocus={(e) => { if (!touched && p.has) e.target.select(); }}
            onChange={(e) => { setPw(e.target.value); setTouched(true); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
        </label>
        {p.has && <p className="muted">Xóa trống ô mật khẩu rồi bấm OK để gỡ mật khẩu.</p>}
        {warn}
      </> : <>
        <p>Mã hóa nội dung của tệp này</p>
        <label className="field">Nhập lại mật khẩu:
          <input type="password" autoFocus aria-label="Nhập lại mật khẩu mã hóa" value={pw2} onChange={(e) => { setPw2(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
        </label>
        {err && <div className="err-text" role="alert">{err}</div>}
        {warn}
      </>}
    </Dialog>
  );
}

/* ---------- Tùy chọn chung (Lưu thành › Công cụ) ---------- */
export function GeneralOptionsDialog(p: { kind: ProtKind; prot: FileProt; onClose: () => void; onApply: (next: FileProt) => void }) {
  const DOT = '\u2022'.repeat(8);
  const [open, setOpen] = useState(p.prot.open ? DOT : '');
  const [mod, setMod] = useState(p.prot.modify ? DOT : '');
  const [t, setT] = useState({ open: false, mod: false });
  const [ro, setRo] = useState(p.prot.readOnlyRec);
  const [confirm, setConfirm] = useState<null | 'open' | 'mod'>(null);
  const [c, setC] = useState('');
  const [err, setErr] = useState('');
  const finish = () => {
    const next: FileProt = { ...p.prot, readOnlyRec: ro };
    if (t.open) next.open = open || null;
    if (t.mod) next.modify = mod ? makeModify(p.kind, mod) : null;
    p.onApply(next);
  };
  const ok = () => {
    if (confirm === null) {
      if (t.open && open) { setConfirm('open'); setC(''); return; }
      if (t.mod && mod) { setConfirm('mod'); setC(''); return; }
      finish(); return;
    }
    const want = confirm === 'open' ? open : mod;
    if (c !== want) { setErr('Mật khẩu xác nhận không giống mật khẩu đã nhập.'); return; }
    setErr('');
    if (confirm === 'open' && t.mod && mod) { setConfirm('mod'); setC(''); return; }
    finish();
  };
  if (confirm) return (
    <Dialog title="Xác nhận mật khẩu" width={380} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <label className="field">{confirm === 'open' ? 'Nhập lại mật khẩu để mở:' : 'Nhập lại mật khẩu để sửa:'}
        <input type="password" autoFocus aria-label="Nhập lại mật khẩu" value={c} onChange={(e) => { setC(e.target.value); setErr(''); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>
      {err && <div className="err-text" role="alert">{err}</div>}
      <p className="muted">Thận trọng: nếu quên mật khẩu thì không thể khôi phục được. Mật khẩu phân biệt chữ hoa, chữ thường.</p>
    </Dialog>
  );
  return (
    <Dialog title="Tùy chọn chung" width={420} onClose={p.onClose}
      footer={<><button className="btn primary" onClick={ok}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="po-sect">Tùy chọn mã hóa tệp cho {DOC_WORD[p.kind].doc} này</div>
      <label className="field">Mật khẩu để mở:
        <input type="password" autoFocus aria-label="Mật khẩu để mở" value={open} onFocus={(e) => { if (!t.open && p.prot.open) e.target.select(); }}
          onChange={(e) => { setOpen(e.target.value); setT((x) => ({ ...x, open: true })); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>
      <div className="po-sect">Tùy chọn chia sẻ tệp cho {DOC_WORD[p.kind].doc} này</div>
      <label className="field">Mật khẩu để sửa:
        <input type="password" aria-label="Mật khẩu để sửa" value={mod} onFocus={(e) => { if (!t.mod && p.prot.modify) e.target.select(); }}
          onChange={(e) => { setMod(e.target.value); setT((x) => ({ ...x, mod: true })); }} onKeyDown={(e) => e.key === 'Enter' && ok()} />
      </label>
      {p.kind !== 'slide' && <label className="field inline"><input type="checkbox" checked={ro} onChange={(e) => setRo(e.target.checked)} />Khuyên mở ở chế độ chỉ đọc</label>}
      <p className="muted">Mật khẩu để mở mã hóa toàn bộ tệp. Mật khẩu để sửa không mã hóa tệp: người không có mật khẩu vẫn mở được ở chế độ Chỉ đọc và chỉ lưu được thành tệp khác.</p>
    </Dialog>
  );
}

/** Mở khóa tệp: tệp có mật khẩu mở → hỏi và giải mã; mật khẩu sửa → hỏi hoặc mở Chỉ đọc; khuyên chỉ đọc → hỏi Có/Không.
    null = người dùng bấm Hủy (không mở tệp, như Office). */
export async function unlockFile(f: OpenedFile, kind: ProtKind): Promise<{ file: OpenedFile; prot: FileProt; readOnly: boolean } | null> {
  let data = f.data, open: string | null = null;
  if (isCfb(new Uint8Array(data, 0, Math.min(8, data.byteLength)))) {
    const c = readCfb(data);
    const { legacyEncrypted, decryptLegacy } = await import('../apps/ooxml/legacy-crypto');
    const ooxml = isEncryptedOoxml(c), legacy = ooxml ? null : legacyEncrypted(c);
    if (ooxml || legacy) {
      const src = data;
      const dec = (pw: string) => (ooxml ? decryptOoxml(src, pw) : decryptLegacy(src, pw));
      let plain: ArrayBuffer | null = null;
      if (kind === 'sheet') try { plain = dec(VELVET); } catch { /* không phải mật khẩu mặc định */ }
      let err: string | undefined;
      while (!plain) {
        const r = await askPassword('open', f.name, err);
        if (typeof r !== 'string') return null;
        // nhường một nhịp cho hộp thoại đóng trước khi tính khóa (100.000 vòng băm)
        await new Promise((res) => setTimeout(res, 30));
        try { plain = dec(r); open = r; } catch (e) { if (e instanceof WrongPassword) err = WRONG; else throw e; }
      }
      data = plain;
    }
  }
  let prot: FileProt = { ...NO_PROT, open };
  let readOnly = false;
  if (!isCfb(new Uint8Array(data, 0, Math.min(8, data.byteLength)))) {
    const r = await readProt(data, kind);
    prot = { ...prot, ...r };
    if (r.modify) {
      let err: string | undefined;
      for (;;) {
        const a = await askPassword('modify', f.name, err, r.user);
        if (a === null) return null;
        if (typeof a !== 'string') { readOnly = true; break; }
        await new Promise((res) => setTimeout(res, 30));
        if (checkModify(kind, r.modify, a)) break;
        err = WRONG;
      }
    } else if (r.readOnlyRec) {
      const c = await askChoice(<>Tác giả muốn bạn mở <b>{raw(f.name)}</b> ở chế độ chỉ đọc, trừ khi cần lưu thay đổi. Mở ở chế độ chỉ đọc?</>,
        [{ id: 'yes', label: 'Có', primary: true }, { id: 'no', label: 'Không' }, { id: 'cancel', label: 'Hủy' }]);
      if (c === 'cancel') return null;
      readOnly = c === 'yes';
    }
  }
  return { file: data === f.data ? f : { ...f, data }, prot, readOnly };
}

/* ---------- trạng thái bảo vệ của một tài liệu ---------- */
export interface FileProtApi {
  kind: ProtKind; prot: FileProt; readOnly: boolean;
  /** đổi cài đặt bảo vệ (đánh dấu tài liệu có thay đổi) */
  setProt: (p: FileProt) => void;
  /** mở hộp Mã hóa bằng mật khẩu / Tùy chọn chung (Tùy chọn chung xong thì gọi then – Lưu thành) */
  openEncrypt: () => void;
  openOptions: (then?: () => void) => void;
}
export function useFileProt(kind: ProtKind, onChange?: () => void) {
  const [prot, setProtS] = useState<FileProt>(NO_PROT);
  const [readOnly, setReadOnly] = useState(false);
  const [dlg, setDlg] = useState<null | { k: 'enc' } | { k: 'opt'; then?: () => void }>(null);
  const protRef = useRef(prot); protRef.current = prot;
  const setProt = (p: FileProt) => { setProtS(p); onChange?.(); };

  /** mở khóa tệp vừa đọc (nếu chưa mở khóa ở bước mở tab): hỏi mật khẩu mở / sửa / khuyên chỉ đọc. null = người dùng hủy */
  const unlock = async (f: OpenedFile): Promise<OpenedFile | null> => {
    const r = f.unlocked ? { file: f, ...f.unlocked } : await unlockFile(f, kind);
    if (!r) return null;
    setProtS(r.prot); setReadOnly(r.readOnly);
    const { unlocked: _u, ...plain } = r.file; void _u;
    return plain;
  };
  /** gói vừa dựng → ghi mật khẩu sửa / khuyên chỉ đọc, mã hóa nếu có mật khẩu mở */
  const seal = (bytes: Uint8Array) => {
    const p = protRef.current;
    return p.open || p.modify || p.readOnlyRec ? sealFile(bytes, kind, p) : Promise.resolve(bytes);
  };
  /** tài liệu mới / mẫu: bỏ mọi bảo vệ */
  const reset = () => { setProtS(NO_PROT); setReadOnly(false); };
  const api: FileProtApi = { kind, prot, readOnly, setProt, openEncrypt: () => setDlg({ k: 'enc' }), openOptions: (then) => setDlg({ k: 'opt', then }) };
  const dialogs: ReactNode = dlg?.k === 'enc'
    ? <EncryptDialog kind={kind} has={!!prot.open} onClose={() => setDlg(null)} onApply={(pw) => {
        setDlg(null); setProt({ ...prot, open: pw });
        notify(pw ? 'Đã đặt mật khẩu mở. Lưu tệp để áp dụng.' : 'Đã gỡ mật khẩu mở. Lưu tệp để áp dụng.');
      }} />
    : dlg?.k === 'opt'
      ? <GeneralOptionsDialog kind={kind} prot={prot} onClose={() => setDlg(null)} onApply={(n) => { const then = dlg.then; setDlg(null); setProt(n); then?.(); }} />
      : null;
  /** nhận trạng thái từ cửa sổ khác của cùng tệp */
  const adopt = (p: FileProt, ro: boolean) => { setProtS(p); setReadOnly(ro); };
  return { api, unlock, seal, reset, adopt, readOnly, setReadOnly, dialogs };
}

/* ---------- thẻ Bảo vệ ở Tệp › Thông tin ---------- */
export function ProtectCard(p: { api: FileProtApi }) {
  const { kind, prot } = p.api;
  const [menu, setMenu] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!menu) return;
    const off = (e: MouseEvent) => { if (!ref.current?.contains(e.target as Node)) setMenu(false); };
    window.addEventListener('mousedown', off); return () => window.removeEventListener('mousedown', off);
  }, [menu]);
  const lines: string[] = [];
  if (prot.open) lines.push(`Cần có mật khẩu để mở ${DOC_WORD[kind].doc} này.`);
  if (prot.modify) lines.push(`Cần có mật khẩu để sửa ${DOC_WORD[kind].doc} này; không có mật khẩu chỉ mở được ở chế độ Chỉ đọc.`);
  if (prot.readOnlyRec) lines.push(`${DOC_WORD[kind].doc[0].toUpperCase() + DOC_WORD[kind].doc.slice(1)} này được đặt luôn mở ở chế độ chỉ đọc.`);
  if (p.api.readOnly) lines.push('Đang mở ở chế độ Chỉ đọc: Lưu sẽ ghi thành tệp mới.');
  return (
    <div className={'info-card prot-card' + (lines.length ? ' on' : '')}>
      <b>{DOC_WORD[kind].protect}</b>
      {lines.length ? lines.map((l) => <p key={l} className="prot-line">{l}</p>) : <p>Kiểm soát người khác được mở hoặc sửa {DOC_WORD[kind].doc} này.</p>}
      <div className="prot-menu-wrap" ref={ref}>
        <button className="btn" aria-haspopup="menu" aria-expanded={menu} onClick={() => setMenu((v) => !v)}><Lock size={15} /> {DOC_WORD[kind].protect} <ChevronDown size={13} /></button>
        {menu && (
          <div className="menu prot-menu" role="menu">
            <button role="menuitem" onClick={() => { setMenu(false); p.api.openEncrypt(); }}>
              <Lock size={16} className="pm-ic" /><b>Mã hóa bằng mật khẩu</b><span>Cần có mật khẩu để mở {DOC_WORD[kind].doc} này.</span>
            </button>
            {kind !== 'slide' && (
              <button role="menuitemcheckbox" aria-checked={prot.readOnlyRec} onClick={() => { setMenu(false); p.api.setProt({ ...prot, readOnlyRec: !prot.readOnlyRec }); }}>
                <BookOpenCheck size={16} className="pm-ic" /><b>{prot.readOnlyRec ? '✓ ' : ''}Luôn mở chỉ đọc</b><span>Hỏi người mở có muốn mở chỉ đọc để tránh vô tình sửa đổi.</span>
              </button>
            )}
            <button role="menuitem" onClick={() => { setMenu(false); p.api.openOptions(); }}>
              <KeyRound size={16} className="pm-ic" /><b>Mật khẩu để sửa…</b><span>Người không có mật khẩu chỉ mở được ở chế độ Chỉ đọc.</span>
            </button>
          </div>
        )}
      </div>
    </div>
  );
}
