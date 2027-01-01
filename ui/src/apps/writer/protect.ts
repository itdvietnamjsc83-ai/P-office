/* Hạn chế chỉnh sửa như Word (w:documentProtection trong settings.xml): Chỉ đọc, Chỉ nhận xét, Chỉ sửa có theo dõi thay đổi.
   Tệp có mật khẩu dừng bảo vệ thì giữ nguyên mã băm khi lưu và hỏi mật khẩu trước khi bỏ hạn chế. */
import type { Cmd, GroupItem, Tab } from '../../shell/types';

export type Protect = 'none' | 'readonly' | 'comments' | 'tracked';
const EDIT: Record<Exclude<Protect, 'none'>, string> = { readonly: 'readOnly', comments: 'comments', tracked: 'trackedChanges' };
const RE = /<w:documentProtection\b[^>]*?(?:\/>|>\s*<\/w:documentProtection>)/;
const attr = (tag: string, n: string) => new RegExp(`\\bw:${n}="([^"]*)"`).exec(tag)?.[1];

/** Đọc chế độ bảo vệ đang bật; xml = thẻ gốc (giữ mã băm mật khẩu khi lưu lại) */
export function readProtect(settings: string | null | undefined): { mode: Protect; xml?: string } {
  const tag = settings ? RE.exec(settings)?.[0] : undefined; if (!tag) return { mode: 'none' };
  const on = attr(tag, 'enforcement'); if (on !== '1' && on !== 'true' && on !== 'on') return { mode: 'none', xml: tag };
  const e = attr(tag, 'edit');
  // "forms" (chỉ điền biểu mẫu): P.Office chưa có biểu mẫu Word → coi như chỉ đọc
  return { mode: e === 'comments' ? 'comments' : e === 'trackedChanges' ? 'tracked' : e === 'readOnly' || e === 'forms' ? 'readonly' : 'none', xml: tag };
}
/** Mã băm mật khẩu dừng bảo vệ (null = không đặt mật khẩu) */
export function protectHash(xml?: string): { alg: string; value: string; salt: string; spin: number } | null {
  if (!xml) return null;
  const value = attr(xml, 'hashValue') ?? attr(xml, 'hash'), salt = attr(xml, 'saltValue') ?? attr(xml, 'salt'); if (!value || !salt) return null;
  const sid = +(attr(xml, 'cryptAlgorithmSid') ?? 0);
  const alg = attr(xml, 'algorithmName') ?? ({ 1: 'MD2', 2: 'MD4', 3: 'MD5', 4: 'SHA-1', 12: 'SHA-256', 13: 'SHA-384', 14: 'SHA-512' } as Record<number, string>)[sid] ?? 'SHA-1';
  return { alg, value, salt, spin: +(attr(xml, 'spinCount') ?? attr(xml, 'cryptSpinCount') ?? 0) };
}
/** Thẻ ghi vào settings.xml. orig: thẻ lúc mở; chế độ không đổi thì ghi lại nguyên văn */
export function protectXml(mode: Protect, orig?: string): string {
  if (mode === readProtect(orig).mode) return orig ?? '';
  return mode === 'none' ? '' : `<w:documentProtection w:edit="${EDIT[mode]}" w:enforcement="1"/>`;
}
export const stripProtect = (settings: string) => settings.replace(RE, '');

/** Lệnh vẫn dùng được khi tài liệu chỉ đọc: xem, tìm, in, đếm từ, so sánh, bảo vệ… */
const VIEW_TABS = new Set(['view', 'ppv']);
const FREE = new Set(['restrict', 'cmp', 'wc', 'a11y', 'find', 'copy', 'spellAuto', 'markup', 'showm', 'rpane', 'prevc', 'nextc', 'showc', 'prev', 'next', 'bnav', 'pgnav', 'nav']);
const CMT = new Set(['newc', 'delc', 'resc', 'renc']);
/** Làm mờ mọi lệnh sửa tài liệu trên thanh lệnh khi đang hạn chế chỉnh sửa */
export function lockTabs(tabs: Tab[], mode: Protect): Tab[] {
  if (mode !== 'readonly' && mode !== 'comments') return tabs;
  const c1 = (c: Cmd): Cmd => (FREE.has(c.id) || (mode === 'comments' && CMT.has(c.id)) ? c : { ...c, disabled: true, lock: true });
  const it = (i: GroupItem): GroupItem => (i.type === 'big' ? { ...i, cmd: c1(i.cmd) } : i.type === 'stack' ? { ...i, rows: i.rows.map((r) => r.map(c1)) } : i.type === 'gallery' ? { ...i, entries: i.entries.map((e) => ({ ...e, onClick: undefined, hover: undefined, onContext: undefined })) } : i);
  return tabs.map((t) => (VIEW_TABS.has(t.id) ? t : { ...t, groups: t.groups.map((g) => ({ ...g, launcher: undefined, items: g.items.map(it) })) }));
}
/** Phím tắt làm đổi tài liệu (Ctrl/Cmd + phím, trừ các phím xem, chép, tìm, lưu, in) */
export function isEditKey(e: KeyboardEvent): boolean {
  if (e.key === 'F9') return true;
  if (e.key === 'F3' && e.shiftKey) return true;
  const mod = e.ctrlKey || e.metaKey;
  if (!mod) return e.altKey && e.shiftKey && /^(Arrow|Key[DKNFM])/.test(e.code || e.key);
  if (e.altKey) return !/^[mM]$/.test(e.key);
  if (/^(Arrow|Home|End|Page|F\d|Control|Shift|Meta|Tab|Escape|Insert)/.test(e.key)) return false;
  return !/^[acfgpsownACFGPSOWN+=\-0]$/.test(e.key) || (e.shiftKey && !/^[sSnN+=]$/.test(e.key));
}

/* ---------- Chặn tác giả: vùng do người khác chặn (data-blk ≠ tôi) phải còn nguyên sau mọi lệnh ---------- */
/** nội dung và định dạng của các đoạn bị người khác chặn trong một khối; bỏ phần tự đổi (số tự động, trường, nhận xét) */
function lockedSigs(html: string, me: string): string[] {
  const t = document.createElement('template'); t.innerHTML = html;
  return Array.from(t.content.querySelectorAll<HTMLElement>('[data-blk]')).filter((e) => e.dataset.blk !== me).map((e) => {
    const c = e.cloneNode(true) as HTMLElement;
    c.querySelectorAll('.fld, a.xref, sup.fnref').forEach((x) => { x.textContent = ''; });
    c.querySelectorAll('mark.cmt').forEach((x) => x.replaceWith(...Array.from(x.childNodes)));
    c.querySelectorAll('.cmt-anchor').forEach((x) => x.remove());
    for (const x of [c, ...Array.from(c.querySelectorAll<HTMLElement>('*'))]) {
      for (const a of ['contenteditable', 'data-hn', 'data-sn', 'data-snx', 'data-nrg', 'data-nlv', 'data-qv', 'data-xv']) x.removeAttribute(a);
      const st = x.getAttribute('style'); if (st?.includes('--')) x.setAttribute('style', st.replace(/--[\w-]+:[^;]*;?\s*/g, '').trim());
      if (!x.getAttribute('style')) x.removeAttribute('style');
    }
    c.normalize(); return c.outerHTML;
  });
}
/** true khi mọi đoạn bị người khác chặn còn nguyên. before/after: HTML các khối cấp đầu trước và sau thao tác */
export function lockedIntact(before: string[], after: string[], me: string): boolean {
  let p = 0, q = 0; const m = Math.min(before.length, after.length);
  while (p < m && before[p] === after[p]) p++;
  while (q < m - p && before[before.length - 1 - q] === after[after.length - 1 - q]) q++;
  before = before.slice(p, before.length - q); after = after.slice(p, after.length - q);
  const has = new Set(after), lost = before.filter((h) => h.includes('data-blk="') && !has.has(h));
  if (!lost.length) return true;
  const old = new Set(before), left = new Map<string, number>();
  for (const h of after) if (!old.has(h) && h.includes('data-blk="')) for (const s of lockedSigs(h, me)) left.set(s, (left.get(s) ?? 0) + 1);
  for (const h of lost) for (const s of lockedSigs(h, me)) { const n = left.get(s) ?? 0; if (!n) return false; left.set(s, n - 1); }
  return true;
}
