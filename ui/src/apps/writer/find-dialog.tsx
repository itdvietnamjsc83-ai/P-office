/* Hộp thoại Tìm và Thay thế của Writer như Word: ba thẻ Tìm / Thay thế / Đi tới, nút Thêm >> mở tùy chọn,
   Tô sáng khi đọc, Đặc biệt ▾, không chặn (vẫn sửa được văn bản phía sau, kéo tiêu đề để dời). */
import { useEffect, useRef, useState } from 'react';
import { Dialog, notify } from '../../shell/ui';
import { findCame, findShare, onForget, rememberFind, shareFind } from '../../shell/find-share';
import { FindField } from '../../shell/find-history';
import { PopupMenu, type MenuItem } from '../../shell/Menu';
import { GOTO_KINDS, LINE_MARK, PARA_MARK, buildIndex, findAll, hitRange, indexOf, replacement, type FindOpts, type GotoKind, type Hit, type TextIndex } from './find';
import { markRanges, reveal } from './mirror';

export type FindTab = 'find' | 'replace' | 'goto';
export type FindDir = 'all' | 'down' | 'up';
/** Lần tìm gần nhất – dùng cho Shift+F4 (lặp lại Tìm) và ngăn Dẫn hướng */
export const lastFind: { opts: FindOpts; dir: FindDir } = { opts: { text: '', matchCase: false, wholeWord: false, wildcards: false }, dir: 'all' };
onForget.add(() => { lastFind.opts = { text: '', matchCase: false, wholeWord: false, wildcards: false }; lastFind.dir = 'all'; });

export const clearMarks = () => { markRanges('find-all', []); markRanges('find-cur', []); };

/** Vị trí vùng chọn hiện tại trong chỉ mục (-1 nếu không ở trong tài liệu) */
export function selSpan(idx: TextIndex, roots: HTMLElement[], saved?: Range | null): { s: number; e: number } | null {
  const sel = window.getSelection();
  let r: Range | null = sel?.rangeCount ? sel.getRangeAt(0) : null;
  if (!r || !roots.some((x) => x.contains(r!.startContainer))) r = saved && roots.some((x) => x.contains(saved.startContainer)) ? saved : null;
  if (!r) return null;
  return { s: indexOf(idx, r.startContainer, r.startOffset), e: indexOf(idx, r.endContainer, r.endOffset) };
}
/** Đưa một kết quả ra giữa màn hình và tô; select = chọn luôn trong tài liệu (tiêu điểm chuyển về tài liệu).
    Đang gõ trong ô tìm thì không chọn – trình duyệt sẽ kéo tiêu điểm khỏi ô tìm. */
export function showHit(idx: TextIndex, h: Hit, select = true): Range | null {
  const r = hitRange(idx, h);
  if (!r) return null;
  if (select) { const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r.cloneRange()); }
  const el = (r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentElement) as HTMLElement | null;
  reveal(el, { block: 'center' });
  markRanges('find-cur', [r]);
  return r;
}
/** Tìm kết quả kế tiếp theo hướng tìm; wrapped = đã quay vòng */
export function nextHit(hits: Hit[], cur: { s: number; e: number } | null, dir: FindDir): { h: Hit | null; wrapped: boolean } {
  if (!hits.length) return { h: null, wrapped: false };
  if (dir === 'up') {
    const at = cur ? cur.s : Infinity;
    const h = [...hits].reverse().find((x) => x.e <= at && !(cur && x.s === cur.s && x.e === cur.e));
    return h ? { h, wrapped: false } : { h: null, wrapped: true };
  }
  const at = cur ? cur.e : 0;
  const h = hits.find((x) => x.s >= at && !(cur && x.s === cur.s && x.e === cur.e && x.s !== x.e));
  if (h) return { h, wrapped: false };
  return dir === 'all' ? { h: hits[0], wrapped: true } : { h: null, wrapped: true };
}

/** kết quả nằm trong đoạn bị tác giả khác chặn (Xem lại › Chặn tác giả): không được thay */
const isLocked = (r: Range) => !!(r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest('[data-blk][contenteditable="false"]');
/** Thay một kết quả: trong một nút chữ thì sửa thẳng (giữ định dạng), có ^p/^l thì dùng lệnh soạn thảo. Theo dõi thay đổi: bọc del/ins. */
export function replaceHit(idx: TextIndex, h: Hit, rep: string, root: HTMLElement, track: ((el: HTMLElement) => void) | null) {
  const r = hitRange(idx, h);
  if (!r || isLocked(r)) return;
  if (track) {
    const del = document.createElement('del'); track(del);
    del.appendChild(r.extractContents()); r.insertNode(del);
    if (rep) { const ins = document.createElement('ins'); track(ins); ins.textContent = rep.replace(new RegExp(`[${PARA_MARK}${LINE_MARK}]`, 'g'), ' '); del.after(ins); }
    return;
  }
  if (rep.includes(PARA_MARK) || rep.includes(LINE_MARK)) {
    root.focus({ preventScroll: true });
    const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r);
    document.execCommand('delete');
    rep.split(new RegExp(`([${PARA_MARK}${LINE_MARK}])`)).forEach((piece) => {
      if (piece === PARA_MARK) document.execCommand('insertParagraph');
      else if (piece === LINE_MARK) document.execCommand('insertLineBreak');
      else if (piece) document.execCommand('insertText', false, piece);
    });
    return;
  }
  if (r.startContainer === r.endContainer && r.startContainer.nodeType === 3) {
    (r.startContainer as Text).replaceData(r.startOffset, r.endOffset - r.startOffset, rep);
    return;
  }
  const start = r.startContainer, so = r.startOffset;
  r.deleteContents();
  if (!rep) return;
  if (start.nodeType === 3 && start.isConnected) (start as Text).insertData(so, rep);
  else r.insertNode(document.createTextNode(rep));
}

const SPECIAL: [string, string][] = [['^p', 'Dấu đoạn'], ['^t', 'Ký tự tab'], ['^l', 'Ngắt dòng thủ công'], ['^?', 'Ký tự bất kỳ'], ['^#', 'Chữ số bất kỳ'], ['^$', 'Chữ cái bất kỳ'], ['^w', 'Khoảng trắng'], ['^s', 'Dấu cách không ngắt'], ['^+', 'Gạch dài —'], ['^=', 'Gạch ngắn –'], ['^~', 'Gạch nối không ngắt'], ['^^', 'Ký tự ^']];
const SPECIAL_REP: [string, string][] = [['^&', 'Nội dung tìm thấy'], ['^p', 'Dấu đoạn'], ['^t', 'Ký tự tab'], ['^l', 'Ngắt dòng thủ công'], ['^s', 'Dấu cách không ngắt'], ['^+', 'Gạch dài —'], ['^=', 'Gạch ngắn –'], ['^^', 'Ký tự ^']];
const WILD: [string, string][] = [['?', 'Một ký tự bất kỳ'], ['*', 'Chuỗi ký tự bất kỳ'], ['<', 'Đầu từ'], ['>', 'Cuối từ'], ['[ ]', 'Một trong các ký tự'], ['[-]', 'Một ký tự trong khoảng'], ['[!]', 'Không phải các ký tự'], ['{n,}', 'Lặp ít nhất n lần'], ['{n,m}', 'Lặp từ n đến m lần'], ['@', 'Lặp một lần trở lên'], ['( )', 'Nhóm (dùng \\1 khi thay)']];

export function FindReplaceDialog(p: {
  tab: FindTab;
  roots: () => HTMLElement[];
  savedRange: () => Range | null;
  onClose: () => void;
  /** sau khi thay: chốt Hoàn tác, chia trang lại */
  onChanged: () => void;
  /** Thay tất cả ở đầu/chân trang: gọi edit cho từng ô có chữ, trả về số chỗ đã thay */
  replaceHf: (edit: (box: HTMLElement) => number) => number;
  track: ((el: HTMLElement) => void) | null;
  /** kết quả đang chọn (chưa đưa vào vùng chọn của tài liệu khi tiêu điểm còn ở hộp thoại) */
  onPick: (r: Range) => void;
  /** Đi tới: trả về thông báo lỗi (hoặc null khi đã tới) */
  goto: (kind: GotoKind, input: string, dir: 0 | 1 | -1) => string | null;
  bookmarks: () => string[];
  /** mở lại do chuyển tab tệp (W54): lấy chữ tìm/thay của hộp dùng chung */
  shared?: boolean;
}) {
  const [tab, setTab] = useState<FindTab>(p.tab);
  useEffect(() => setTab(p.tab), [p.tab]);
  const init = p.shared ? findShare.text : (() => { const t = window.getSelection()?.toString() ?? ''; return t && t.length < 256 && !/[\r\n]/.test(t) ? t : findShare.text || lastFind.opts.text; })();
  const [text, setText] = useState(init);
  const [rep, setRep] = useState(findShare.rep); // đóng hộp, mở lại hay sang tệp khác vẫn còn chữ thay
  useEffect(() => { shareFind({ text, rep, tab }); }, [text, rep, tab]);
  const kept = p.shared ? (findShare.opts as { o: Omit<FindOpts, 'text'>; dir: FindDir; more: boolean } | undefined) : undefined;
  const [more, setMore] = useState(kept?.more ?? false);
  const [o, setO] = useState<Omit<FindOpts, 'text'>>(kept?.o ?? { matchCase: lastFind.opts.matchCase, wholeWord: lastFind.opts.wholeWord, wildcards: lastFind.opts.wildcards, prefix: lastFind.opts.prefix, suffix: lastFind.opts.suffix });
  const [dir, setDir] = useState<FindDir>(kept?.dir ?? lastFind.dir);
  useEffect(() => { shareFind({ opts: { o, dir, more } }); }, [o, dir, more]);
  const [msg, setMsg] = useState('');
  const [gk, setGk] = useState<GotoKind>('page');
  const [gv, setGv] = useState('');
  const [menu, setMenu] = useState<null | { items: MenuItem[]; x: number; y: number }>(null);
  const findRef = useRef<HTMLInputElement>(null);
  const repRef = useRef<HTMLInputElement>(null);
  const lastFocus = useRef<'f' | 'r'>('f');
  const curHit = useRef<Range | null>(null);
  useEffect(() => () => clearMarks(), []);
  // bấm chuột vào tài liệu để đặt con trỏ → tìm tiếp từ chỗ đó
  useEffect(() => {
    const down = (e: MouseEvent) => { if (p.roots().some((r) => r.contains(e.target as Node))) { curHit.current = null; markRanges('find-cur', []); } };
    document.addEventListener('mousedown', down, true);
    return () => document.removeEventListener('mousedown', down, true);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps
  /** vị trí bắt đầu tìm: kết quả vừa tìm được (nếu còn), không thì vùng chọn của tài liệu */
  const from = (idx: TextIndex, roots: HTMLElement[]) => {
    const r = curHit.current;
    if (r && r.startContainer.isConnected && roots.some((x) => x.contains(r.startContainer))) return { s: indexOf(idx, r.startContainer, r.startOffset), e: indexOf(idx, r.endContainer, r.endOffset) };
    return selSpan(idx, roots, p.savedRange());
  };
  const pick = (r: Range | null) => { curHit.current = r; if (r) p.onPick(r.cloneRange()); };
  /** Đóng: chữ tìm thấy được chọn trong tài liệu như Word */
  const close = () => {
    if (tab === 'replace' && rep) rememberFind(text, rep); else rememberFind(text);
    const r = curHit.current;
    if (r && r.startContainer.isConnected) {
      const root = p.roots().find((x) => x.contains(r.startContainer));
      root?.focus({ preventScroll: true });
      const s = window.getSelection()!; s.removeAllRanges(); s.addRange(r);
    }
    p.onClose();
  };
  const opts = (): FindOpts => ({ text, ...o });
  const remember = (rp?: string) => { lastFind.opts = opts(); lastFind.dir = dir; rememberFind(text, rp); };
  const keepFocus = () => (lastFocus.current === 'r' ? repRef : findRef).current?.focus({ preventScroll: true });

  const findNext = (): boolean => {
    remember();
    if (!text) { setMsg('Nhập nội dung cần tìm.'); return false; }
    const roots = p.roots();
    const idx = buildIndex(roots);
    const hits = findAll(idx, opts());
    if (!hits.length) { setMsg(`Không tìm thấy “${text}”.`); markRanges('find-cur', []); keepFocus(); return false; }
    const { h, wrapped } = nextHit(hits, from(idx, roots), dir);
    if (!h) { setMsg(dir === 'up' ? 'Đã tìm đến đầu tài liệu.' : 'Đã tìm đến cuối tài liệu.'); keepFocus(); return false; }
    pick(showHit(idx, h, false));
    const k = hits.indexOf(h) + 1;
    setMsg(`${wrapped ? 'Đã tìm hết tài liệu, quay lại từ đầu. ' : ''}Kết quả ${k}/${hits.length}.`);
    keepFocus();
    return true;
  };
  const replaceOne = () => {
    remember(rep);
    const roots = p.roots();
    const idx = buildIndex(roots);
    const hits = findAll(idx, opts());
    const cur = from(idx, roots);
    const h = cur ? hits.find((x) => x.s === cur.s && x.e === cur.e) : undefined, at = h ? hitRange(idx, h) : null;
    if (at && isLocked(at)) { setMsg('Chỗ này nằm trong vùng bị tác giả khác chặn nên không thay được.'); findNext(); return; }
    if (h) {
      const root = roots.find((r) => r.contains(hitRange(idx, h)?.startContainer ?? null)) ?? roots[roots.length - 1];
      replaceHit(idx, h, replacement(rep, idx.text.slice(h.s, h.e), h.groups, !!o.wildcards), root, p.track);
      // tìm tiếp từ sau chỗ vừa thay
      const idx2 = buildIndex(roots);
      const after = hitRange(idx2, { s: h.s + replacement(rep, idx.text.slice(h.s, h.e), h.groups, !!o.wildcards).length, e: h.s + replacement(rep, idx.text.slice(h.s, h.e), h.groups, !!o.wildcards).length });
      curHit.current = after;
      p.onChanged();
    }
    findNext();
  };
  const replaceAll = () => {
    remember(rep);
    if (!text) { setMsg('Nhập nội dung cần tìm.'); return; }
    const roots = p.roots();
    const idx = buildIndex(roots);
    let hits = findAll(idx, opts());
    if (dir !== 'all') {
      const cur = from(idx, roots);
      if (cur) hits = hits.filter((h) => (dir === 'down' ? h.s >= cur.s : h.e <= cur.e));
    }
    // vùng bị tác giả khác chặn thì bỏ qua, báo số chỗ
    const found = hits.length;
    if (roots.some((x) => x.querySelector('[data-blk][contenteditable="false"]'))) hits = hits.filter((h) => { const r = hitRange(idx, h); return !r || !isLocked(r); });
    const lock = found - hits.length;
    const put = (ix: TextIndex, list: Hit[], rs: HTMLElement[], track: typeof p.track) => {
      for (const h of [...list].reverse()) {
        const root = rs.find((r) => r.contains(hitRange(ix, h)?.startContainer ?? null)) ?? rs[rs.length - 1];
        replaceHit(ix, h, replacement(rep, ix.text.slice(h.s, h.e), h.groups, !!o.wildcards), root, track);
      }
    };
    // Tất cả: cả đầu trang và chân trang (ô riêng của từng phần; dấu đoạn/ngắt dòng trong chữ thay chỉ dùng cho thân bài)
    const inHf = dir !== 'all' || /\^[pl]/.test(rep) ? 0 : p.replaceHf((box) => { const ix = buildIndex(box), hs = findAll(ix, opts()); put(ix, hs, [box], null); return hs.length; });
    if (!hits.length && !inHf) { setMsg(lock ? `Không thay được: ${lock} chỗ nằm trong vùng bị tác giả khác chặn.` : `Không tìm thấy “${text}”.`); return; }
    // nhiều chỗ trong tài liệu dài: vẽ dòng báo trước rồi mới thay, người dùng biết máy đang làm
    if (hits.length > 400) { setMsg(`Đang thay ${hits.length.toLocaleString('vi-VN')} chỗ…`); requestAnimationFrame(() => setTimeout(finish)); } else finish();
    function finish() {
    put(idx, hits, roots, p.track);
    clearMarks(); curHit.current = null;
    p.onChanged();
    const done = `${(hits.length + inHf).toLocaleString('vi-VN')} chỗ${inHf ? `, gồm ${inHf.toLocaleString('vi-VN')} chỗ ở đầu trang, chân trang` : ''}${lock ? `; bỏ qua ${lock.toLocaleString('vi-VN')} chỗ trong vùng bị tác giả khác chặn` : ''}`;
    setMsg(`Đã xong. Đã thay ${done}.`);
    notify(`Đã thay ${done}.`);
    keepFocus();
    }
  };
  const highlightAll = () => {
    remember();
    const idx = buildIndex(p.roots());
    const hits = findAll(idx, opts());
    markRanges('find-all', hits.map((h) => hitRange(idx, h)).filter((r): r is Range => !!r));
    setMsg(hits.length ? `Đã tô sáng ${hits.length} kết quả.` : `Không tìm thấy “${text}”.`);
  };
  const pickHist = (f?: string, r?: string) => { if (f !== undefined) setText(f); if (r !== undefined) setRep(r); setMsg(''); };
  const doGoto = (d: 0 | 1 | -1) => { const e = p.goto(gk, gv, d); setMsg(e ?? ''); };
  const insertCode = (code: string) => {
    const tgt = lastFocus.current === 'r' && tab === 'replace' ? 'r' : 'f';
    if (tgt === 'r') setRep((v) => v + code); else setText((v) => v + code);
    setTimeout(() => (tgt === 'r' ? repRef : findRef).current?.focus(), 0);
  };
  const specialMenu = (e: React.MouseEvent) => {
    const r = (e.currentTarget as HTMLElement).getBoundingClientRect();
    const list = o.wildcards && lastFocus.current === 'f' ? WILD : lastFocus.current === 'r' && tab === 'replace' ? SPECIAL_REP : SPECIAL;
    setMenu({ x: r.left, y: r.bottom + 2, items: list.map(([c, l]) => ({ label: `${l}   ${c}`, onClick: () => insertCode(c.replace(/ /g, '').replace('[-]', '[-]')) })) });
  };
  const onKey = (e: React.KeyboardEvent) => { if (e.key === 'Enter') { e.preventDefault(); if (tab === 'goto') doGoto(0); else findNext(); } };
  const ck = (k: keyof Omit<FindOpts, 'text'>, label: string, disabled = false) => (
    <label className="check"><input type="checkbox" disabled={disabled} checked={!!o[k] && !disabled} onChange={(e) => setO((x) => ({ ...x, [k]: e.target.checked }))} /> {label}</label>
  );
  const optLine = [o.matchCase && 'Phân biệt hoa/thường', o.wholeWord && 'Cả từ', o.wildcards && 'Ký tự đại diện', o.prefix && 'Khớp tiền tố', o.suffix && 'Khớp hậu tố', dir === 'down' ? 'Tìm xuống' : dir === 'up' ? 'Tìm lên' : ''].filter(Boolean).join(', ');
  const footer = tab === 'goto' ? (
    <>
      <button className="btn" onClick={() => doGoto(-1)}>Trước</button>
      <button className="btn primary" onClick={() => doGoto(gv.trim() ? 0 : 1)}>{gv.trim() ? 'Đi tới' : 'Tiếp'}</button>
      <button className="btn" onClick={close}>Đóng</button>
    </>
  ) : (
    <>
      <button className="btn" onClick={() => setMore((v) => !v)}>{more ? '<< Bớt' : 'Thêm >>'}</button>
      <span style={{ flex: 1 }} />
      {tab === 'find' && <button className="btn" title="Tô sáng khi đọc: tô mọi kết quả" onClick={(e) => { const r = (e.currentTarget as HTMLElement).getBoundingClientRect(); setMenu({ x: r.left, y: r.bottom + 2, items: [{ label: 'Tô sáng tất cả', onClick: highlightAll }, { label: 'Xóa tô sáng', onClick: () => { clearMarks(); setMsg(''); } }] }); }}>Tô sáng khi đọc ▾</button>}
      {tab === 'replace' && <button className="btn" onClick={replaceOne}>Thay thế</button>}
      {tab === 'replace' && <button className="btn" onClick={replaceAll}>Thay tất cả</button>}
      <button className="btn primary" onClick={findNext}>Tìm tiếp</button>
      <button className="btn" onClick={close}>Đóng</button>
    </>
  );
  const gotoLabel = GOTO_KINDS.find((x) => x[0] === gk)![2];
  return (
    <Dialog title="Tìm và Thay thế" onClose={close} width={560} modeless footer={footer}>
      <div className="seg" role="tablist">
        <button role="tab" className={tab === 'find' ? 'on' : ''} onClick={() => setTab('find')}>Tìm</button>
        <button role="tab" className={tab === 'replace' ? 'on' : ''} onClick={() => setTab('replace')}>Thay thế</button>
        <button role="tab" className={tab === 'goto' ? 'on' : ''} onClick={() => setTab('goto')}>Đi tới</button>
      </div>
      {tab !== 'goto' ? (
        <div className="fr-body">
          <label className="field">Tìm<FindField kind="find" pair={tab === 'replace'} onPick={pickHist}><input ref={findRef} value={text} autoFocus={!(p.shared && findCame.quiet)} onFocus={() => (lastFocus.current = 'f')} onChange={(e) => setText(e.target.value)} onKeyDown={onKey} /></FindField></label>
          {optLine && <div className="muted small">Tùy chọn: {optLine}</div>}
          {tab === 'replace' && <label className="field">Thay bằng<FindField kind="replace" onPick={pickHist}><input ref={repRef} value={rep} onFocus={() => (lastFocus.current = 'r')} onChange={(e) => setRep(e.target.value)} onKeyDown={onKey} /></FindField></label>}
          {more && (
            <fieldset className="fr-more">
              <legend>Tùy chọn tìm</legend>
              <label className="field inline">Tìm<select value={dir} onChange={(e) => setDir(e.target.value as FindDir)}><option value="all">Tất cả</option><option value="down">Xuống</option><option value="up">Lên</option></select></label>
              <div className="fr-grid">
                {ck('matchCase', 'Phân biệt chữ hoa/thường', !!o.wildcards)}
                {ck('prefix', 'Khớp tiền tố', !!o.wildcards || !!o.wholeWord)}
                {ck('wholeWord', 'Chỉ tìm cả từ', !!o.wildcards)}
                {ck('suffix', 'Khớp hậu tố', !!o.wildcards || !!o.wholeWord)}
                {ck('wildcards', 'Dùng ký tự đại diện')}
              </div>
              <div className="fr-row"><button className="btn" onMouseDown={(e) => e.preventDefault()} onClick={specialMenu}>Đặc biệt ▾</button></div>
            </fieldset>
          )}
          {!more && <div className="muted small">Ký tự đặc biệt: ^p dấu đoạn, ^t tab, ^l ngắt dòng, ^? ký tự bất kỳ, ^# chữ số; ô Thay bằng: ^& là nội dung tìm thấy.</div>}
        </div>
      ) : (
        <div className="fr-goto">
          <label className="field">Đi tới đâu
            <select size={9} value={gk} onChange={(e) => { setGk(e.target.value as GotoKind); setGv(''); setMsg(''); }}>{GOTO_KINDS.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select>
          </label>
          <div>
            {gk === 'bm' ? (
              <label className="field">{gotoLabel}<select value={gv} onChange={(e) => setGv(e.target.value)}><option value="">(chọn)</option>{p.bookmarks().map((b) => <option key={b}>{b}</option>)}</select></label>
            ) : (
              <label className="field">{gotoLabel}<input value={gv} autoFocus onChange={(e) => setGv(e.target.value)} onKeyDown={onKey} /></label>
            )}
            <div className="muted small">Nhập + hoặc – để đi tới tương đối so với vị trí hiện tại. Ví dụ: +4 sẽ tiến bốn mục.</div>
          </div>
        </div>
      )}
      {msg && <div className="fr-msg" role="status">{msg}</div>}
      {menu && <PopupMenu items={menu.items} x={menu.x} y={menu.y} onClose={() => setMenu(null)} />}
    </Dialog>
  );
}
