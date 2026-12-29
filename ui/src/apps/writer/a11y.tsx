/* Kiểm tra trợ năng như Word: danh sách từng đối tượng có vấn đề, bấm để tới đúng chỗ, sửa ngay trong ngăn.
   Lỗi: ảnh/hình thiếu văn bản thay thế, bảng nhiều hàng thiếu hàng tiêu đề. Cảnh báo: chữ khó đọc trên nền, đề mục nhảy cấp.
   data-deco="1": hình trang trí (Word: adec:decorative) – không cần mô tả. */
import { bgOf as rawBg } from './shade-cut';
import { useState } from 'react';
import { X } from 'lucide-react';
import { parseColor, contrast } from './a11y-color';

export type A11yKind = 'alt' | 'header' | 'contrast' | 'level';
export interface A11yIssue { kind: A11yKind; el: HTMLElement; label: string; sev: 'err' | 'warn' }
const TITLE: Record<A11yKind, string> = { alt: 'Thiếu văn bản thay thế', header: 'Bảng thiếu hàng tiêu đề', contrast: 'Chữ khó đọc trên nền', level: 'Đề mục nhảy cấp' };
const short = (s: string, n = 46) => { const t = s.replace(/[\u200b\u00a0]/g, ' ').replace(/\s+/g, ' ').trim(); return t.length > n ? t.slice(0, n) + '…' : t; };

export const isHeaderRow = (r: HTMLTableRowElement | undefined) => !!r && (r.parentElement?.tagName === 'THEAD' || (r.cells.length > 0 && Array.from(r.cells).every((x) => x.tagName === 'TH' || x.dataset.hdr === '1')));
const bgOf = (e: HTMLElement | null, stop: Element): [number, number, number] => {
  for (let x = e; x; x = x.parentElement) { const c = parseColor(rawBg(x as HTMLElement)); if (c && c[3] > 0.5) return [c[0], c[1], c[2]]; if (x === stop) break; }
  return [255, 255, 255];
};
export function checkA11y(ed: HTMLElement | null): A11yIssue[] {
  if (!ed) return [];
  const out: A11yIssue[] = [], skip = (e: Element) => !!e.closest('.pg-gap, .pg-ovl, .toc');
  let nImg = 0;
  ed.querySelectorAll<HTMLElement>('img, .shape, .chart, .wsh').forEach((e) => {
    if (skip(e) || e.parentElement?.closest('.shape, .chart, .wsh, .obj-group, .kobj')) return;
    nImg++;
    // hình có chữ bên trong đã đọc được, không cần mô tả
    if (e.dataset.deco === '1' || (e.getAttribute('alt') ?? e.dataset.alt ?? '').trim() || (!e.matches('img, .chart') && (e.textContent ?? '').trim())) return;
    out.push({ kind: 'alt', el: e, sev: 'err', label: `${e.matches('.chart') ? 'Biểu đồ' : e.matches('img') ? 'Ảnh' : 'Hình vẽ'} ${nImg}${(() => { const b = e.closest('p, li, td'); const t = short(b?.textContent ?? '', 30); return t ? ` – ${t}` : ''; })()}` });
  });
  let nT = 0;
  ed.querySelectorAll<HTMLTableElement>('table').forEach((t) => {
    if (skip(t) || t.parentElement?.closest('table')) return;
    nT++;
    const rows = Array.from(t.rows).filter((r) => !r.closest('.pg-gap') && !r.classList.contains('pg-gap'));
    // bảng chỉ dùng để dàn trang (không viền) không phải bảng số liệu
    const line = rows.some((r) => Array.from(r.cells).some((c) => { const s = getComputedStyle(c); return parseFloat(s.borderTopWidth) > 0 && s.borderTopStyle !== 'none' && s.borderTopStyle !== 'hidden'; }));
    if (rows.length < 2 || !line || isHeaderRow(rows[0])) return;
    out.push({ kind: 'header', el: t, sev: 'err', label: `Bảng ${nT} – ${short(rows[0].textContent ?? '', 30) || 'hàng đầu trống'}` });
  });
  let prev = 0;
  ed.querySelectorAll<HTMLElement>('h1:not(.title), h2, h3, h4, h5, h6, p[data-outline]').forEach((h) => {
    if (skip(h) || !(h.textContent ?? '').trim()) return;
    const l = h.dataset.outline ? +h.dataset.outline || 1 : +h.tagName[1];
    if (prev && l > prev + 1) out.push({ kind: 'level', el: h, sev: 'warn', label: `Cấp ${prev} rồi tới cấp ${l}: ${short(h.textContent ?? '', 30)}` });
    prev = l;
  });
  const seen = new Set<HTMLElement>(), tw = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
  for (let n = tw.nextNode(); n; n = tw.nextNode()) {
    const p = n.parentElement!; if (!/\p{L}|\d/u.test((n as Text).data) || seen.has(p)) continue; seen.add(p);
    const st = getComputedStyle(p), c = parseColor(st.color); if (!c || c[3] < 0.5) continue;
    if (c[0] + c[1] + c[2] < 150 && !p.closest('[style*="background"], mark, td, th')) continue; // chữ đen trên nền trắng
    if (skip(p) || p.closest('.shape, .chart, .wsh, .kobj, .eq, .brk')) continue;
    const r = contrast([c[0], c[1], c[2]], bgOf(p, ed)), big = parseFloat(st.fontSize) >= 24 || (parseFloat(st.fontSize) >= 18.6 && +st.fontWeight >= 700);
    if (r < (big ? 3 : 4.5)) out.push({ kind: 'contrast', el: p, sev: 'warn', label: `${short((n as Text).data, 30)} (${r.toFixed(1).replace('.', ',')}:1)` });
  }
  return out;
}

export function A11yPane(p: { issues: A11yIssue[]; onGo: (e: HTMLElement) => void; onAlt: (e: HTMLElement, v: string, deco?: boolean) => void; onHeader: (t: HTMLElement) => void; onClose: () => void }) {
  const [open, setOpen] = useState<HTMLElement | null>(null);
  const [alt, setAlt] = useState('');
  const kinds = (['alt', 'header', 'contrast', 'level'] as const).filter((k) => p.issues.some((i) => i.kind === k));
  return (
    <aside className="pane right review-pane a11y-pane" aria-label="Kiểm tra trợ năng">
      <div className="pane-h">Kiểm tra trợ năng <button className="icon-btn" aria-label="Đóng ngăn Kiểm tra trợ năng" onClick={p.onClose}><X size={14} /></button></div>
      <div className="rv-sum"><b>{p.issues.length ? `${p.issues.length} vấn đề` : 'Không phát hiện vấn đề trợ năng'}</b></div>
      {kinds.map((k) => (
        <section key={k}>
          <div className="a11y-k">{TITLE[k]} ({p.issues.filter((i) => i.kind === k).length})</div>
          {p.issues.filter((i) => i.kind === k).map((i, n) => (
            <div key={n} className={'rv-item' + (open === i.el ? ' cur' : '')} onClick={() => { p.onGo(i.el); if (open !== i.el) { setOpen(i.el); setAlt(''); } }}>
              <div>{i.label}</div>
              {open === i.el && k === 'alt' && (
                <div onClick={(e) => e.stopPropagation()}>
                  <textarea aria-label="Văn bản thay thế" placeholder="Mô tả ngắn nội dung hình" value={alt} onChange={(e) => setAlt(e.target.value)} />
                  <div className="rv-act"><button disabled={!alt.trim()} onClick={() => p.onAlt(i.el, alt.trim())}>Thêm mô tả</button><button onClick={() => p.onAlt(i.el, '', true)}>Hình trang trí</button></div>
                </div>
              )}
              {open === i.el && k === 'header' && <div className="rv-act"><button onClick={(e) => { e.stopPropagation(); p.onHeader(i.el); }}>Dùng hàng đầu làm tiêu đề</button></div>}
            </div>
          ))}
        </section>
      ))}
    </aside>
  );
}
