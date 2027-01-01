import { fmtShortcut } from './shortcuts';
import { ChevronDown } from 'lucide-react';
import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import type { Cmd, Group, GroupItem, Tab } from './types';
import { useMenu } from './Menu';

function CmdView({ c }: { c: Cmd }) {
  const title = [c.tip ?? c.label, c.shortcut && `(${fmtShortcut(c.shortcut)})`].filter(Boolean).join(' ');
  if (c.size === 'select') {
    const s = (
      <select
        className="rb-select"
        style={{ width: c.width ?? 120 }}
        value={c.value}
        title={title}
        aria-label={c.label}
        disabled={c.disabled}
        onChange={(e) => c.onChange?.(e.target.value)}
        onMouseDown={(e) => e.stopPropagation()}
      >
        {c.options?.map((o) => (
          <option key={o}>{o}</option>
        ))}
      </select>
    );
    if (c.edit) return <ComboCmd c={c} title={title}>{s}</ComboCmd>;
    if (!c.labeled) return s;
    // có nhãn như nhóm Co giãn vừa trang của Excel: biểu tượng + "Chiều rộng:" + danh sách
    const I = c.icon;
    return <label className="rb-sel-l" title={title}>{I && <I size={15} strokeWidth={1.4} />}<span>{c.label}:</span>{s}</label>;
  }
  if (c.size === 'input') return <InputCmd c={c} title={title} />;
  if (c.size === 'stepper') {
    const step = (d: '-1' | '+1') => () => c.onChange?.(d);
    return (
      <span className={'rb-step' + (c.disabled ? ' disabled' : '')} title={title}>
        <span className="rb-step-l">{c.label}</span>
        <button className="rb-step-b" aria-label={c.label + ': giảm'} disabled={c.disabled} onMouseDown={(e) => e.preventDefault()} onClick={step('-1')}>−</button>
        <b className="rb-step-v">{c.value}</b>
        <button className="rb-step-b" aria-label={c.label + ': tăng'} disabled={c.disabled} onMouseDown={(e) => e.preventDefault()} onClick={step('+1')}>+</button>
      </span>
    );
  }
  const Icon = c.icon;
  const cls = ['rb-btn', c.size ?? 'small', c.active ? 'active' : '', c.disabled ? 'disabled' : ''].join(' ');
  if (c.menu) return <MenuCmd c={c} cls={cls} title={title} />;
  return (
    <button
      className={cls}
      title={title}
      aria-label={c.size === 'icon' ? c.label : undefined}
      disabled={c.disabled}
      // giữ vùng chọn trong trang soạn thảo khi bấm lệnh
      onMouseDown={(e) => e.preventDefault()}
      onClick={c.onClick}
      onDoubleClick={c.onDoubleClick}
    >
      {Icon && (
        <span className="rb-ic">
          <Icon size={c.size === 'big' ? 26 : 16} strokeWidth={1.75} />
          {c.swatch && <i className="swatch" style={{ background: c.swatch }} />}
        </span>
      )}
      {!Icon && c.glyph && <span className="rb-ic rb-glyph" aria-hidden="true">{c.glyph}</span>}
      {c.size !== 'icon' && <span className="rb-label">{c.label}</span>}
    </button>
  );
}

/** ô nhập chữ trên Ribbon (vd. Thiết kế bảng › Tên bảng): Enter hoặc rời ô thì áp dụng, Esc trả lại giá trị cũ */
/** danh sách thả xuống gõ được: ô nhập nằm trên danh sách, chừa mũi tên bên phải */
function ComboCmd({ c, title, children }: { c: Cmd; title: string; children: ReactNode }) {
  const [v, setV] = useState(c.value ?? '');
  const st = useRef<'' | 'skip' | 'typed'>(''), prev = useRef<HTMLElement | null>(null);
  useEffect(() => { setV(c.value ?? ''); st.current = ''; }, [c.value]);
  // Enter/Esc: trả bàn phím về chỗ đang làm (ô bảng tính, trang chiếu…) như ô cỡ chữ của Office
  const leave = (el: HTMLInputElement) => { el.blur(); if (!document.activeElement || document.activeElement === document.body) prev.current?.focus({ preventScroll: true }); };
  return (
    <span className="rb-combo">
      {children}
      <input className="rb-combo-in" value={v} title={title} aria-label={c.label + ' (gõ số)'} disabled={c.disabled} inputMode="decimal"
        onChange={(e) => { st.current = 'typed'; setV(e.target.value); }} onFocus={(e) => { prev.current = e.relatedTarget as HTMLElement | null; e.currentTarget.select(); }} onMouseDown={(e) => e.stopPropagation()}
        onBlur={() => { const go = st.current === 'typed' && v.trim() !== '' && v !== c.value; st.current = ''; if (go) c.onChange?.(v); setV(c.value ?? ''); }}
        onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Enter') { e.preventDefault(); leave(e.currentTarget); } if (e.key === 'Escape') { st.current = ''; leave(e.currentTarget); } }} />
    </span>
  );
}

function InputCmd({ c, title }: { c: Cmd; title: string }) {
  const [v, setV] = useState(c.value ?? '');
  const skip = useRef(false);
  useEffect(() => setV(c.value ?? ''), [c.value]);
  const I = c.icon;
  const done = () => { if (skip.current) { skip.current = false; return; } if (v !== (c.value ?? '')) c.onChange?.(v); };
  return (
    <label className="rb-sel-l rb-inp" title={title}>
      {I && <I size={15} strokeWidth={1.4} />}<span>{c.label}:</span>
      <input className="rb-input" style={{ width: c.width ?? 110 }} value={v} aria-label={c.label} disabled={c.disabled}
        onChange={(e) => setV(e.target.value)} onBlur={done} onMouseDown={(e) => e.stopPropagation()}
        onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Enter') (e.currentTarget as HTMLInputElement).blur(); if (e.key === 'Escape') { skip.current = true; setV(c.value ?? ''); (e.currentTarget as HTMLInputElement).blur(); } }} />
    </label>
  );
}

/** thư viện trên Ribbon (Kiểu ô, Kiểu bảng…): rê chuột xem trước; nút ▾ mở toàn bộ thư viện */
function GalleryView({ it }: { it: Extract<GroupItem, { type: 'gallery' }> }) {
  const m = useMenu();
  const box = useRef<HTMLDivElement>(null);
  const on = useRef<number | null>(null);
  // cửa sổ rộng: thư viện giãn ngang hết chỗ trống của Ribbon (styles.css .rb-gallery); mọi mẫu nằm gọn một hàng thì ô mẫu cao hết khung
  const [one, setOne] = useState(false), [more, setMore] = useState(0);
  useLayoutEffect(() => {
    const el = box.current; if (!el || it.cls) return;
    const rb = el.closest<HTMLElement>('.ribbon'), base = it.entries.length;
    const fit = () => {
      const k = Array.from(el.children) as HTMLElement[]; if (!k.length) return;
      setOne(k[k.length - 1].offsetTop === k[0].offsetTop);
      if (!rb || !it.extra?.length) return;
      // chỗ thư viện có thể chiếm trừ phần các mẫu chính đã dùng, mỗi mẫu phụ tính 112 px
      const room = rb.clientWidth - 10 - Array.from(rb.children).reduce((s, g) => s + (g as HTMLElement).offsetWidth, 0) + el.offsetWidth;
      setMore(Math.max(0, Math.min(it.extra.length, Math.floor((room - 10 - k.slice(0, base).reduce((s, b) => s + b.offsetWidth + 4, 0)) / 112))));
    };
    fit(); const ro = new ResizeObserver(fit); ro.observe(el); if (rb) ro.observe(rb); return () => ro.disconnect();
  }, [it.entries.length, it.extra?.length, it.cls]);
  const entries = more && it.extra ? [...it.entries, ...it.extra.slice(0, more)] : it.entries;
  const leave = () => { if (on.current !== null) { entries[on.current]?.hover?.(false); on.current = null; } };
  useEffect(() => leave, []); // eslint-disable-line react-hooks/exhaustive-deps
  return (
    <div className={'rb-gal-wrap' + (it.cls ? ' ' + it.cls : '')}>
      <div className={'rb-gallery' + (one ? ' one' : '')} ref={box} style={{ minWidth: it.width }} onMouseLeave={leave}>
        {entries.map((e, i) => (
          <button
            key={e.label + i}
            className={'gal-item' + (e.active ? ' on' : '')}
            onMouseDown={(ev) => ev.preventDefault()}
            onMouseEnter={() => { if (on.current !== i) { leave(); if (e.hover) { on.current = i; e.hover(true); } } }}
            onClick={() => { leave(); e.onClick?.(); }}
            onContextMenu={e.onContext ? (ev) => { ev.preventDefault(); e.onContext!(ev); } : undefined}
            title={e.title}
            aria-label={e.title ?? e.label}
          >
            {e.preview ?? <span style={e.style}>{e.label}</span>}
          </button>
        ))}
      </div>
      {it.more && <button className="rb-gal-more" title="Thêm" aria-label="Thêm kiểu" onMouseDown={(ev) => ev.preventDefault()} onClick={() => box.current && m.openBelow(box.current, it.more!(), it.moreCols)}><ChevronDown size={12} /></button>}
      {m.node}
    </div>
  );
}

function MenuCmd({ c, cls, title }: { c: Cmd; cls: string; title: string }) {
  const m = useMenu();
  const Icon = c.icon;
  const items = () => (typeof c.menu === 'function' ? c.menu() : c.menu ?? []);
  const open = (e: React.MouseEvent) => m.openBelow((e.currentTarget as HTMLElement).closest('.rb-split, .rb-btn') as HTMLElement, items(), c.menuCols);
  const icon = Icon && (
    <span className="rb-ic">
      <Icon size={c.size === 'big' ? 26 : 16} strokeWidth={1.75} />
      {c.swatch && <i className="swatch" style={{ background: c.swatch }} />}
    </span>
  );
  if (c.onClick) {
    // nút tách: phần chính + mũi tên
    return (
      <span className={'rb-split ' + (c.size ?? 'small') + (c.active ? ' active' : '')}>
        <button className={cls} title={title} aria-label={c.size === 'icon' ? c.label : undefined} disabled={c.disabled} onMouseDown={(e) => e.preventDefault()} onClick={c.onClick}>
          {icon}
          {c.size !== 'icon' && <span className="rb-label">{c.label}</span>}
        </button>
        <button className="rb-caret" title={c.label + ' – tùy chọn'} disabled={c.lock} onMouseDown={(e) => e.preventDefault()} onClick={open}>
          <ChevronDown size={11} />
        </button>
        {m.node}
      </span>
    );
  }
  return (
    <>
      <button className={cls + ' has-menu'} title={title} aria-label={c.size === 'icon' ? c.label : undefined} disabled={c.disabled} onMouseDown={(e) => e.preventDefault()} onClick={open}>
        {icon}
        {c.size !== 'icon' && <span className="rb-label">{c.label}</span>}
        <ChevronDown size={11} className="rb-dd" />
      </button>
      {m.node}
    </>
  );
}

function ItemView({ it }: { it: GroupItem }) {
  if (it.type === 'big') return <CmdView c={it.cmd} />;
  if (it.type === 'gallery') return <GalleryView it={it} />;
  return (
    <div className="rb-stack">
      {it.rows.map((row, i) => (
        <div className="rb-row" key={i}>
          {row.map((c) => (
            <CmdView key={c.id} c={c} />
          ))}
        </div>
      ))}
    </div>
  );
}

function GroupView({ g }: { g: Group }) {
  return (
    <div className={'rb-group' + (g.items.some((it) => it.type === 'gallery') ? ' grow' : '')} data-g={g.id}>
      <div className="rb-gbody">
        {g.items.map((it, i) => (
          <ItemView key={i} it={it} />
        ))}
      </div>
      <div className="rb-glabel">
        {g.label}
        {g.launcher && (
          <button className="rb-launch" title={`Mở hộp thoại ${g.label}`} onMouseDown={(e) => e.preventDefault()} onClick={g.launcher}>
            {/* biểu tượng mở hộp thoại kiểu Office: góc khung + mũi tên chéo xuống phải */}
            <svg width="12" height="12" viewBox="0 0 12 12" fill="none" stroke="currentColor" strokeWidth="1.25" strokeLinecap="square">
              <path d="M1.5 8V1.5H8" />
              <path d="M4.5 4.5L10 10" />
              <path d="M10.5 5.8V10.5H5.8" strokeLinejoin="miter" />
            </svg>
          </button>
        )}
      </div>
    </div>
  );
}

export function RibbonBody({ tab }: { tab: Tab }) {
  return (
    <div className="ribbon" role="toolbar" aria-label={tab.label}
      onWheel={(e) => { const r = e.currentTarget; if (!e.ctrlKey && Math.abs(e.deltaY) > Math.abs(e.deltaX) && r.scrollWidth > r.clientWidth) r.scrollLeft += e.deltaMode === 1 ? e.deltaY * 30 : e.deltaY; /* cửa sổ hẹp: lăn chuột để tới các nhóm bên phải */ }}>
      {tab.groups.map((g) => (
        <GroupView key={g.id} g={g} />
      ))}
    </div>
  );
}

/** Màn trong máy gập / máy tính bảng (dự thảo 3.20): MỘT hàng lệnh lớn cho ngón tay thay cho Ribbon nhiều tầng.
    Lấy lần lượt các lệnh của từng nhóm (bỏ thư viện – xem ở bảng Thêm), hàng vuốt ngang được; nút Thêm cố định cuối hàng mở đủ lệnh. */
export function TouchRow({ tab, onMore, moreOn }: { tab: Tab; onMore: () => void; moreOn: boolean }) {
  return (
    <div className="t-row">
      <div className="t-scroll" role="toolbar" aria-label={tab.label}>
        {tab.groups.map((g) => {
          // Bộ nhớ tạm: Cắt/Sao chép/Dán đã có ở menu chạm giữ – để ở bảng Thêm cho hàng lệnh gọn
          if (g.id === 'clip') return null;
          const cmds = g.items.flatMap((it) => (it.type === 'big' ? [it.cmd] : it.type === 'stack' ? it.rows.flat() : []));
          if (!cmds.length) return null;
          return (
            <div className="t-grp" data-g={g.id} key={g.id} title={g.label}>
              {cmds.map((c) => <CmdView key={c.id} c={c.size === 'big' ? { ...c, size: 'small' } : c} />)}
            </div>
          );
        })}
      </div>
      <button className={'t-more-btn' + (moreOn ? ' on' : '')} aria-expanded={moreOn} onMouseDown={(e) => e.preventDefault()} onClick={onMore}>
        Thêm <ChevronDown size={14} />
      </button>
    </div>
  );
}

/** Gom tất cả lệnh để phục vụ ô tìm lệnh */
export function flattenCommands(tabs: Tab[]): { cmd: Cmd; tab: Tab; group: Group }[] {
  const out: { cmd: Cmd; tab: Tab; group: Group }[] = [];
  for (const tab of tabs)
    for (const group of tab.groups)
      for (const it of group.items) {
        const add = (cmd: Cmd) => {
          if (cmd.size === 'select' || cmd.size === 'input' || cmd.size === 'stepper') return;
          if (cmd.onClick || !cmd.menu) out.push({ cmd, tab, group });
          // các mục trong menu cũng tìm được bằng ô tìm lệnh
          if (cmd.menu && typeof cmd.menu !== 'function')
            cmd.menu.forEach((m, i) => m.label && !m.header && !m.sep && m.onClick && out.push({ cmd: { id: `${cmd.id}-${i}`, label: `${cmd.label} › ${m.label}`, icon: cmd.icon, onClick: m.onClick }, tab, group }));
        };
        if (it.type === 'big') add(it.cmd);
        if (it.type === 'stack') it.rows.flat().forEach(add);
      }
  return out;
}
