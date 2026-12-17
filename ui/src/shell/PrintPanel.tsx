/* Bảng In (trang Tệp › In) dùng chung ba ứng dụng: máy in, số bản, phạm vi,
   in một mặt / hai mặt, trang số 1 luôn ở mặt trước, nhiều trang trên một tờ.
   Mỗi lựa chọn có hình minh họa nhỏ thay cho mô tả dài. */
import { createContext, type ReactNode } from 'react';
import { VisualSelect } from './ui';
import type { Duplex, PerSheet, PrintOpts, PrintRange } from './print-opts';

export const PrintOptsCtx = createContext<PrintOpts | null>(null);

const A = 'var(--accent, #2563eb)', D = '#475569';
const S = (c: ReactNode) => <svg width={16} height={16} viewBox="0 0 16 16" fill="none" aria-hidden="true">{c}</svg>;
const sheet = (x: number, y: number, w: number, h: number, fill = '#fff') => <rect x={x} y={y} width={w} height={h} rx={0.8} fill={fill} stroke={D} strokeWidth={0.8} />;
const lines = (x: number, y: number, w: number, n: number, gap = 2) => Array.from({ length: n }, (_, i) => <line key={i} x1={x} x2={x + w * (i === n - 1 ? 0.6 : 1)} y1={y + i * gap} y2={y + i * gap} stroke={D} strokeOpacity={0.55} strokeWidth={0.7} />);
const num = (t: string, x: number, y: number, c = A, sz = 6) => <text x={x} y={y} fontSize={sz} fontWeight={700} fill={c} textAnchor="middle" fontFamily="Inter, system-ui, sans-serif">{t}</text>;

export const rangeIcon: Record<PrintRange, ReactNode> = {
  all: S(<>{sheet(5.5, 1, 9, 11)}{sheet(3.5, 2.5, 9, 11)}{sheet(1.5, 4, 9, 11)}{lines(3.3, 7.5, 5.4, 3)}</>),
  cur: S(<>{sheet(3, 1.5, 10, 13)}{lines(5, 5, 6, 3)}<path d="M5.2 11.2l1.6 1.6 3.2-3.4" stroke={A} strokeWidth={1.4} strokeLinecap="round" strokeLinejoin="round" /></>),
  custom: S(<>{sheet(1.5, 2, 6, 8)}{sheet(8.5, 2, 6, 8)}{num('1', 4.5, 8.3)}{num('3', 11.5, 8.3)}<path d="M2 13.5h12" stroke={A} strokeWidth={1.2} strokeDasharray="1.6 1.2" /></>),
  odd: S(<>{sheet(1.5, 3, 6, 9)}{sheet(8.5, 3, 6, 9, '#f1f5f9')}{num('1', 4.5, 9.7)}{num('2', 11.5, 9.7, '#94a3b8')}</>),
  even: S(<>{sheet(1.5, 3, 6, 9, '#f1f5f9')}{sheet(8.5, 3, 6, 9)}{num('1', 4.5, 9.7, '#94a3b8')}{num('2', 11.5, 9.7)}</>),
};
export const duplexIcon: Record<Duplex, ReactNode> = {
  one: S(<>{sheet(3.5, 1.5, 9, 13)}{lines(5.5, 5, 5, 4)}</>),
  long: S(<>{sheet(5, 1.5, 8.5, 12.5, '#eef2ff')}{sheet(2.5, 2.5, 8.5, 12)}{lines(4.3, 6, 5, 3)}<path d="M13.6 4.5c1.6 1.4 1.6 5.6 0 7M13.6 11.5l-1.2-.2M13.6 11.5l.4-1.1" stroke={A} strokeWidth={1.1} strokeLinecap="round" /></>),
  short: S(<>{sheet(2.5, 1.5, 11, 8.5, '#eef2ff')}{sheet(1.5, 3, 11, 8.5)}{lines(3.5, 6, 6.5, 2)}<path d="M4.5 13.4c2 1.5 5.6 1.5 7.6 0M12.1 13.4l-.2-1.2M12.1 13.4l-1.1.4" stroke={A} strokeWidth={1.1} strokeLinecap="round" /></>),
  manual: S(<>{sheet(1.5, 1.5, 8, 11)}{lines(3.2, 5, 4.5, 3)}<path d="M10.5 14.5v-4.2c0-.6.9-.6.9 0V12m0-2.4c0-.6.9-.6.9 0V12m0-1.8c0-.6.9-.6.9 0V12m0-1c0-.6.9-.6.9 0v1.8c0 1.5-.8 2.7-2.4 2.7h-.6" stroke={A} strokeWidth={0.9} strokeLinecap="round" strokeLinejoin="round" /></>),
};
export const perSheetIcon = (n: PerSheet): ReactNode => {
  const rot = n === 2 || n === 6;
  const [w, h] = rot ? [14, 10] : [10, 14];
  const x0 = (16 - w) / 2, y0 = (16 - h) / 2;
  const [c, r] = n === 1 ? [1, 1] : n === 2 ? [2, 1] : n === 4 ? [2, 2] : n === 6 ? [3, 2] : n === 9 ? [3, 3] : [4, 4];
  const cw = (w - 1.6) / c, rh = (h - 1.6) / r;
  return S(<>{sheet(x0, y0, w, h)}{Array.from({ length: c * r }, (_, i) => <rect key={i} x={x0 + 0.8 + (i % c) * cw + 0.35} y={y0 + 0.8 + Math.floor(i / c) * rh + 0.35} width={cw - 0.7} height={rh - 0.7} fill={A} fillOpacity={0.28} />)}</>);
};
const oddFrontIcon = S(<>{sheet(0.8, 2.5, 6, 9)}{sheet(9.2, 2.5, 6, 9)}{num('Bìa', 3.8, 8, D, 3.6)}{num('1', 12.2, 9.3)}<path d="M7.6 7h1" stroke={D} strokeWidth={0.8} /><path d="M1.5 14.2h5" stroke={D} strokeWidth={0.8} strokeDasharray="1 1" /></>);
const printerIcon = S(<><rect x={4} y={1.5} width={8} height={4} rx={0.6} stroke={D} strokeWidth={1} /><rect x={1.5} y={5.5} width={13} height={6} rx={1.2} stroke={D} strokeWidth={1} fill="#fff" /><rect x={4} y={9.5} width={8} height={5} rx={0.5} fill="#fff" stroke={D} strokeWidth={1} /><circle cx={12} cy={7.6} r={0.7} fill={A} /></>);
const colorIcon = {
  auto: S(<><rect x={1.5} y={4.5} width={13} height={6} rx={1.2} stroke={D} strokeWidth={1} fill="#fff" /><rect x={4} y={9.5} width={8} height={5} rx={0.5} fill="#fff" stroke={D} strokeWidth={1} /><circle cx={4} cy={2.5} r={1.3} fill="#0ea5e9" /><circle cx={8} cy={2.5} r={1.3} fill="#111" /><circle cx={12} cy={2.5} r={1.3} fill="#e11d48" /></>),
  color: S(<>{sheet(3, 1.5, 10, 13)}<path d="M5 5.5h6" stroke="#2563eb" strokeWidth={1.3} /><path d="M5 8h6" stroke="#16a34a" strokeWidth={1.3} /><path d="M5 10.5h4" stroke="#e11d48" strokeWidth={1.3} /></>),
  mono: S(<>{sheet(3, 1.5, 10, 13)}<path d="M5 5.5h6M5 8h6M5 10.5h4" stroke="#111" strokeWidth={1.3} /></>),
};
const pdfIcon = S(<>{sheet(3, 1.5, 10, 13)}{num('PDF', 8, 10.2, '#dc2626', 4.4)}</>);

export type { PrinterInfo } from './desktop';
import type { PrinterInfo } from './desktop';

export function PrintPanel(p: {
  opts: PrintOpts; setOpts: (o: PrintOpts) => void;
  printer: string; setPrinter: (v: string) => void; printers: PrinterInfo[];
  hasCur?: boolean;
}) {
  const o = p.opts;
  const set = (x: Partial<PrintOpts>) => p.setOpts({ ...o, ...x });
  const printerOpts = [
    ...p.printers.map((x) => ({ value: 'printer:' + x.name, label: (x.label || x.name) + (x.isDefault ? ' (mặc định)' : ''), icon: printerIcon })),
    { value: 'default', label: p.printers.length ? 'Hộp thoại in của hệ thống…' : 'Máy in hệ thống (chọn trong hộp thoại in)', icon: printerIcon },
    { value: 'pdf', label: 'Lưu thành PDF', icon: pdfIcon },
  ];
  const duplex = o.duplex !== 'one';
  // máy in thật đang chọn đặt in đen trắng hay màu (bản cài đặt đọc từ hệ điều hành; không biết: undefined)
  const curMono = p.printer.startsWith('printer:') ? p.printers.find((x) => 'printer:' + x.name === p.printer)?.mono : undefined;
  return (
    <div className="print-opts">
      <label className="field">Số bản <input type="number" min={1} max={999} value={o.copies} onChange={(e) => set({ copies: Math.max(1, Math.min(999, +e.target.value || 1)) })} style={{ width: 64 }} /></label>
      <label className="field">Máy in <VisualSelect value={printerOpts.some((x) => x.value === p.printer) ? p.printer : printerOpts[0].value} options={printerOpts} onChange={p.setPrinter} width={300} ariaLabel="Máy in" /></label>
      <div className="po-sect">Cài đặt</div>
      <label className="field">Màu <VisualSelect<'auto' | 'color' | 'mono'> value={o.color ?? 'auto'} width={300} ariaLabel="Màu in" onChange={(v) => set({ color: v })} options={[
        { value: 'auto', label: 'Theo cài đặt máy in' + (curMono === undefined ? '' : curMono ? ' (đang đặt: đen trắng)' : ' (đang đặt: màu)'), icon: colorIcon.auto },
        { value: 'color', label: 'In màu', icon: colorIcon.color },
        { value: 'mono', label: 'In đen trắng – chữ mọi màu in đen', icon: colorIcon.mono },
      ]} /></label>
      <label className="field">Phạm vi <VisualSelect<PrintRange> value={o.range} width={300} ariaLabel="Phạm vi in" onChange={(v) => set({ range: v })} options={[
        { value: 'all', label: 'In tất cả các trang', icon: rangeIcon.all },
        ...(p.hasCur ? [{ value: 'cur' as const, label: 'Trang hiện tại', icon: rangeIcon.cur }] : []),
        { value: 'custom', label: 'Phạm vi tùy chỉnh', icon: rangeIcon.custom },
        { value: 'odd', label: 'Chỉ trang lẻ', icon: rangeIcon.odd },
        { value: 'even', label: 'Chỉ trang chẵn', icon: rangeIcon.even },
      ]} /></label>
      <label className="field">Trang <input placeholder="vd: 1-3, 5, p2s3" value={o.pages} onChange={(e) => set({ pages: e.target.value, range: 'custom' })} style={{ width: 180 }} title="Số trang in trên trang; trang 2 của section 3 viết p2s3; cả section 4 viết s4" /></label>
      <label className="field">Mặt in <VisualSelect<Duplex> value={o.duplex} width={300} ariaLabel="In một mặt hay hai mặt" onChange={(v) => set({ duplex: v })} options={[
        { value: 'one', label: 'In một mặt', icon: duplexIcon.one },
        { value: 'long', label: 'In hai mặt – lật theo cạnh dài', icon: duplexIcon.long },
        { value: 'short', label: 'In hai mặt – lật theo cạnh ngắn', icon: duplexIcon.short },
        { value: 'manual', label: 'In hai mặt thủ công (lật giấy bằng tay)', icon: duplexIcon.manual },
      ]} /></label>
      {duplex && (
        <label className="chk po-chk" title="Khi có trang bìa hoặc section đánh số lại từ 1, phần mềm tự chèn trang trắng để trang số 1 (và mọi trang số lẻ mở đầu dãy số) in ở mặt trước của tờ mới – như sách đóng quyển.">
          <input type="checkbox" checked={o.oddFront} onChange={(e) => set({ oddFront: e.target.checked })} /> <span className="po-ico">{oddFrontIcon}</span> Trang số 1 luôn ở mặt trước tờ mới (tự chèn trang trắng)
        </label>
      )}
      {o.duplex === 'manual' && (
        <label className="chk po-chk" title="Bật nếu sau khi lật xấp giấy, mặt sau bị in lệch thứ tự (tùy máy in trả giấy úp hay ngửa).">
          <input type="checkbox" checked={o.backReverse} onChange={(e) => set({ backReverse: e.target.checked })} /> Mặt sau in ngược thứ tự
        </label>
      )}
      <label className="field">Theo bộ <VisualSelect<'1' | '0'> value={o.collate ? '1' : '0'} width={300} ariaLabel="In theo bộ" onChange={(v) => set({ collate: v === '1' })} options={[
        { value: '1', label: 'Theo bộ: 1,2,3 · 1,2,3', icon: S(<>{sheet(1.5, 3, 5, 7)}{sheet(4, 5, 5, 7)}{num('1', 3.9, 8.5, A, 4)}{num('2', 6.4, 10.5, A, 4)}{sheet(9.5, 3, 5, 7)}{num('1', 12, 8.5, A, 4)}</>) },
        { value: '0', label: 'Không theo bộ: 1,1 · 2,2 · 3,3', icon: S(<>{sheet(1.5, 3, 5, 7)}{sheet(4, 5, 5, 7)}{num('1', 6.4, 10.5, A, 4)}{sheet(9.5, 3, 5, 7)}{num('2', 12, 8.5, A, 4)}</>) },
      ]} /></label>
      <label className="field">Số trang/tờ <VisualSelect<PerSheet> value={o.perSheet} width={300} ariaLabel="Số trang trên một tờ" onChange={(v) => set({ perSheet: v })} options={([1, 2, 4, 6, 9, 16] as PerSheet[]).map((n) => ({ value: n, label: `${n} trang/tờ`, icon: perSheetIcon(n) }))} /></label>
    </div>
  );
}
