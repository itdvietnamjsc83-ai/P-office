/* Hộp Cỡ hàng và cột của Sheet (duyệt 31/12/2026, S86): đặt độ rộng cột, chiều cao hàng theo cm, mm, đơn vị Excel hoặc điểm ảnh.
   Bốn nút nhanh làm ngay trên trang tính để nhìn thấy kết quả; Hủy trả về như lúc mở hộp, OK gộp mọi việc thành một bước hoàn tác. */
import { useState } from 'react';
import { Dialog } from '../../shell/ui';
import type { SheetData } from './model';
import { fmtUnit, fromUnit, loadUnit, minCols, printWidth, rowNeeds, sameSize, saveUnit, toUnit, wOf, type SizeUnit, type TextAt } from './sizes';

export type SizeAxis = 'c' | 'r';
export interface SizeOps { set: (axis: SizeAxis, l: number[], px: number, lock: boolean) => void; lock: (axis: SizeAxis, l: number[], on: boolean) => void; fit: (axis: SizeAxis, l: number[]) => void; def: (axis: SizeAxis, l: number[]) => void; page: (l: number[]) => void }
const num = (x: string) => (x.trim() === '' ? NaN : Number(x.trim().replace(',', '.')));

export function SizeRcDialog({ axis, sheet, mdw, picked, used, nameOf, can, txt, ops, onUnit, onOk, onCancel }: {
  axis: SizeAxis; sheet: SheetData; mdw: number; /** các cột, hàng đang chọn */ picked: Record<SizeAxis, number[]>; /** các cột, hàng có nội dung */ used: Record<SizeAxis, number[]>;
  nameOf: (axis: SizeAxis, l: number[]) => string; can: Record<SizeAxis, boolean>; txt: TextAt; ops: SizeOps; onUnit: (u: SizeUnit) => void; onOk: () => void; onCancel: () => void;
}) {
  const [t, setT] = useState<SizeAxis>(axis), [all, setAll] = useState(false), [u, setU] = useState<SizeUnit>(loadUnit), [lock, setLock] = useState(true), [typed, setTyped] = useState<string | null>(null);
  const col = t === 'c', l = all ? used[t] : picked[t], cur = sameSize(sheet, t, l), shown = cur === null ? '' : fmtUnit(toUnit(cur, t, u, mdw), u), v = typed ?? shown;
  const NU = u === 'xl' ? (col ? 'ký tự' : 'điểm') : u === 'px' ? 'điểm ảnh' : u, max = fromUnit(col ? 255 : 409, t, 'xl', mdw), n = num(v), px = fromUnit(n, t, u, mdw), empty = v.trim() === '', bad = !empty && (!(n >= 0) || px > max + 1);
  const need = !empty && !bad && px > 0 && sheet.full !== false ? Math.max(0, ...(col ? minCols(sheet, l, txt) : rowNeeds(sheet, l, txt)).values()) : 0, f = (p: number, k: SizeUnit) => fmtUnit(toUnit(p, t, k, mdw), k);
  const total = col ? used.c.reduce((a, c) => a + (l.includes(c) && px > 0 ? px : wOf(sheet, c)), 0) : 0;
  const ok = () => { if (bad) return; if (!empty) { if (typed !== null && v.trim() !== shown) ops.set(t, l, px, lock); else ops.lock(t, l, lock); } onOk(); };
  const quick = (fn: () => void) => () => { setTyped(null); fn(); };
  return (
    <Dialog title="Cỡ hàng và cột" width={430} onClose={onCancel} footer={<><button className="btn primary" disabled={bad || !can[t]} onClick={ok}>OK</button><button className="btn" onClick={onCancel}>Hủy</button></>}>
      <div className="rc-size">
        <div className="seg" role="tablist">{(['c', 'r'] as const).map((k) => <button key={k} role="tab" aria-selected={t === k} className={t === k ? 'on' : ''} onClick={() => { setT(k); setAll(false); setTyped(null); }}>{k === 'c' ? 'Độ rộng cột' : 'Chiều cao hàng'}</button>)}</div>
        <label className="rc-row"><span>Áp dụng cho</span><select aria-label="Áp dụng cho" value={all ? 'a' : 's'} onChange={(e) => { setAll(e.target.value === 'a'); setTyped(null); }}><option value="s">{nameOf(t, picked[t])}</option><option value="a">{col ? 'Mọi cột của bảng' : 'Mọi hàng của bảng'}</option></select></label>
        <div className="rc-row"><span>{col ? 'Độ rộng' : 'Chiều cao'}</span><span className="rc-val">
          <input key={t} autoFocus aria-label={col ? 'Độ rộng cột' : 'Chiều cao hàng'} inputMode="decimal" value={v} placeholder={cur === null ? 'khác nhau' : ''} onFocus={(e) => e.target.select()} onChange={(e) => setTyped(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); ok(); } }} />
          <select aria-label="Đơn vị" value={u} onChange={(e) => { const k = e.target.value as SizeUnit; if (typed !== null && !empty && !bad) setTyped(fmtUnit(toUnit(px, t, k, mdw), k)); setU(k); saveUnit(k); onUnit(k); }}><option value="cm">cm</option><option value="mm">mm</option><option value="xl">{col ? 'ký tự (Excel)' : 'điểm (Excel)'}</option><option value="px">điểm ảnh</option></select></span></div>
        <div className="rc-btns">
          <button className="btn" disabled={!can[t]} onClick={quick(() => ops.fit(t, l))}>Vừa đủ nội dung</button>
          <button className="btn" disabled={!can[t] || l.length < 2} onClick={quick(() => ops.set(t, l, l.reduce((a, i) => a + (col ? wOf(sheet, i) : (sheet.rowH?.[i] ?? sheet.defRowH ?? 24)), 0) / l.length, lock))}>Chia đều</button>
          <button className="btn" disabled={!can[t]} onClick={quick(() => ops.def(t, l))}>Về mặc định</button>
          {col && <button className="btn" disabled={!can.c || !used.c.length} title="Chia bề ngang trang in cho các cột có nội dung theo tỉ lệ đang có" onClick={quick(() => ops.page(used.c))}>Vừa bề ngang trang in</button>}
        </div>
        <label className="chk"><input type="checkbox" checked={lock} onChange={(e) => setLock(e.target.checked)} />Giữ cỡ này, không tự co khi kéo hàng, cột khác</label>
        <div className={'rc-note' + (bad || (need && px < need - 1) ? ' warn' : '')} role={bad ? 'alert' : 'status'}>
          {empty ? (col ? 'Các cột này đang có cỡ khác nhau. Nhập một số để đặt bằng nhau.' : 'Các hàng này đang có cỡ khác nhau. Nhập một số để đặt bằng nhau.')
            : bad ? `Nhập số từ 0 đến ${f(max, u)} ${NU}.`
              : px === 0 ? (col ? 'Cỡ 0 là ẩn cột.' : 'Cỡ 0 là ẩn hàng.')
                : need && px < need - 1 ? `${col ? 'Nhỏ hơn mức hiện đủ nội dung trong cột.' : 'Nhỏ hơn mức hiện đủ chữ trong hàng.'} Chỗ nào không đủ sẽ được giữ ở mức vừa đủ (nhiều nhất ${f(need, u)} ${NU}).`
                  : `Bằng ${f(px, 'cm')} cm trên giấy, ${f(px, 'xl')} ${col ? 'ký tự' : 'điểm'} trong Excel.` + (col ? ` Cả bảng rộng ${f(total, 'cm')} cm, vùng in rộng ${f(printWidth(sheet), 'cm')} cm.` : '')}
        </div>
      </div>
    </Dialog>
  );
}
