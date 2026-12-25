/* Hộp Đếm từ: cả tài liệu, và phần đang bôi đen khi có vùng chọn. */
import { useState } from 'react';
import { Dialog } from '../../shell/ui';
import { countLines, countText } from './count';

export function WordsDialog(p: { roots: (HTMLElement | null)[]; notes: string[]; pages: number; range: Range | null; onClose: () => void }) {
  const [rows] = useState(() => {
    const doc = countText(p.roots, p.notes), dl = countLines(p.roots);
    const rg = p.range && !p.range.collapsed && p.roots.some((r) => r?.contains(p.range!.commonAncestorContainer)) ? p.range : null;
    let sel: ReturnType<typeof countText> | null = null, sl = 0;
    if (rg) { const d = document.createElement('div'); d.appendChild(rg.cloneContents()); sel = countText([d], []); sl = countLines(p.roots, rg); }
    const f = (l: string, a: number, b?: number) => ({ l, a, b });
    return [
      f('Trang', p.pages), f('Từ', doc.words, sel?.words), f('Ký tự (không dấu cách)', doc.chars, sel?.chars), f('Ký tự (có dấu cách)', doc.charsSp, sel?.charsSp),
      f('Đoạn', doc.paras, sel?.paras), f('Dòng', dl, sel ? sl : undefined),
    ];
  });
  const sel = rows.some((r) => r.b !== undefined), n = (v?: number) => (v === undefined ? '' : v.toLocaleString('vi-VN'));
  return (
    <Dialog title="Đếm từ" onClose={p.onClose} width={sel ? 420 : 340} footer={<button className="btn primary" onClick={p.onClose}>Đóng</button>}>
      <table className="wc-tb">
        {sel && <thead><tr><th /><th>Vùng chọn</th><th>Cả tài liệu</th></tr></thead>}
        <tbody>{rows.map((r) => <tr key={r.l}><td>{r.l}</td>{sel && <td className="n">{n(r.b)}</td>}<td className="n">{n(r.a)}</td></tr>)}</tbody>
      </table>
    </Dialog>
  );
}
