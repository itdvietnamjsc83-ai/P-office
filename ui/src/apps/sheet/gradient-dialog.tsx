/* Hộp Hiệu ứng tô (thẻ Tô màu của Định dạng ô) và hộp Gộp kiểu ô từ sổ khác */
import { useEffect, useMemo, useState } from 'react';
import { raw } from '../../i18n/raw';
import { Dialog } from '../../shell/ui';
import { FT, openFile } from '../../shell/files';
import type { GradFill, NamedStyle } from './model';
import { ColorDrop } from './color-drop';
import { GRAD_KINDS, gradImage, makeGrad, readGrad, variants, type GradKind } from './gradient';
import { askOpenBooks, type OpenBook } from './open-books';

export function FillEffectsDialog(p: { init?: GradFill; base?: string; theme?: string[]; kinds?: GradKind[]; onClose: () => void; onOk: (g: GradFill) => void }) {
  const was = useMemo(() => readGrad(p.init), [p.init]);
  const [c1, setC1] = useState(was?.c1 ?? '#FFFFFF'), [c2, setC2] = useState(was?.c2 ?? p.base ?? '#217346');
  const [k, setK] = useState<GradKind>(was?.k ?? 'h'), [v, setV] = useState(was?.v ?? 0);
  const g = makeGrad(k, v, c1, c2);
  return (
    <Dialog title="Hiệu ứng tô" width={500} onClose={p.onClose} footer={<><button className="btn primary" onClick={() => p.onOk(g)}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div className="fe-dlg">
        <div className="fe-l">
          <b>Màu</b>
          <div className="fe-two"><div className="field"><span>Màu 1</span><ColorDrop label="Màu 1" value={c1} auto="Trắng" autoColor="#FFFFFF" theme={p.theme} onChange={(c) => setC1(c ?? '#FFFFFF')} /></div><div className="field"><span>Màu 2</span><ColorDrop label="Màu 2" value={c2} auto="Trắng" autoColor="#FFFFFF" theme={p.theme} onChange={(c) => setC2(c ?? '#FFFFFF')} /></div></div>
          <b>Kiểu tô</b>
          {GRAD_KINDS.filter(([id]) => !p.kinds || p.kinds.includes(id)).map(([id, l]) => <label key={id} className="check"><input type="radio" name="fe-k" checked={k === id} onChange={() => { setK(id); setV(0); }} /> {l}</label>)}
        </div>
        <div className="fe-r">
          <b>Biến thể</b>
          <div className="fe-vars">{Array.from({ length: variants(k) }, (_, i) => <button type="button" key={i} aria-label={`Biến thể ${i + 1}`} aria-pressed={v === i} className={v === i ? 'on' : ''} style={{ backgroundImage: gradImage(makeGrad(k, i, c1, c2)) }} onClick={() => setV(i)} />)}</div>
          <b>Xem mẫu</b>
          <div className="fe-sample" aria-label="Xem mẫu" style={{ backgroundImage: gradImage(g) }} />
        </div>
      </div>
    </Dialog>
  );
}

export function MergeStylesDialog(p: { clash: (list: NamedStyle[]) => string[]; onClose: () => void; onOk: (from: string, list: NamedStyle[], replace: boolean) => void }) {
  const [books, setBooks] = useState<OpenBook[] | null>(null), [at, setAt] = useState(0), [err, setErr] = useState('');
  const [ask, setAsk] = useState<{ from: string; list: NamedStyle[]; names: string[] } | null>(null);
  useEffect(() => { let on = true; void askOpenBooks().then((b) => { if (on) setBooks(b); }); return () => { on = false; }; }, []);
  const take = (from: string, list: NamedStyle[]) => {
    if (!list.length) { setErr(`“${from}” không có kiểu ô riêng để gộp.`); return; }
    const names = p.clash(list); if (names.length) setAsk({ from, list, names }); else p.onOk(from, list, false);
  };
  const file = async () => {
    setErr('');
    try {
      const f = await openFile([FT.xlsx]); if (!f) return;
      const { readXlsx } = await import('./xlsx'), { customStyles } = await import('./cell-styles');
      take(f.name, customStyles((await readXlsx(f.data)).book));
    } catch (e) { setErr(`Không đọc được tệp: ${(e as Error).message}`); }
  };
  if (ask) return (
    <Dialog title="Gộp kiểu" width={400} onClose={p.onClose} footer={<><button className="btn primary" onClick={() => p.onOk(ask.from, ask.list, true)}>Thay bằng kiểu của sổ kia</button><button className="btn" onClick={() => p.onOk(ask.from, ask.list, false)}>Giữ kiểu hiện có</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div>Hai sổ có kiểu trùng tên nhưng khác định dạng:</div>
      <ul className="ms-names">{ask.names.map((n) => <li key={n}>{raw(n)}</li>)}</ul>
    </Dialog>
  );
  const cur = books?.[at];
  return (
    <Dialog title="Gộp kiểu" width={380} onClose={p.onClose} footer={<><button className="btn primary" disabled={!cur} onClick={() => cur && take(cur.name, cur.styles)}>OK</button><button className="btn" onClick={p.onClose}>Hủy</button></>}>
      <div>Gộp kiểu ô từ sổ đang mở</div>
      <div className="pick-list" role="listbox" aria-label="Sổ đang mở" style={{ height: 110 }}>
        {books?.map((b, i) => <div key={b.id} role="option" aria-selected={i === at} className={i === at ? 'on' : ''} onClick={() => { setAt(i); setErr(''); }} onDoubleClick={() => take(b.name, b.styles)}>{raw(b.name)}</div>)}
        {books && !books.length && <div className="pl-empty">Không có sổ nào khác đang mở.</div>}
      </div>
      <div><button className="btn" onClick={() => void file()}>Chọn tệp khác…</button></div>
      {err && <div className="err-text" role="alert">{err}</div>}
      <p className="muted small">Kiểu trùng tên thì hỏi trước khi thay.</p>
    </Dialog>
  );
}
