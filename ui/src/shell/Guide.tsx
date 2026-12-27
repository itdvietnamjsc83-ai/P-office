/* Hướng dẫn sử dụng và Bảng phím tắt ngay trong phần mềm: đọc được khi không có mạng, không phụ thuộc trang GitHub */
import { useEffect, useMemo, useRef, useState } from 'react';
import md from '../../../docs/HUONG_DAN_SU_DUNG.md?raw';
import { parseGuide, spans, type Block } from './guide-md';
import { Dialog } from './ui';

const KEYS = 'Bảng phím tắt';
const open = (section: string) => { window.dispatchEvent(new CustomEvent('po-guide', { detail: section })); };
export const showGuide = () => open('');
export const showKeys = () => open(KEYS);

const Text = ({ s }: { s: string }) => <>{spans(s).map((x, i) => x.k === 'b' ? <b key={i}>{x.text}</b> : x.k === 'i' ? <i key={i}>{x.text}</i> : x.k === 'code' ? <code key={i}>{x.text}</code> : x.text)}</>;

function View({ b }: { b: Block }) {
  switch (b.t) {
    case 'h': return b.level < 2 ? null : <h3>{b.text}</h3>;
    case 'p': return <p><Text s={b.text} /></p>;
    case 'quote': return <blockquote><Text s={b.text} /></blockquote>;
    case 'code': return <pre>{b.text}</pre>;
    case 'list': {
      const items = b.items.map((x, i) => <li key={i}>{x.map((y, j) => <View key={j} b={y} />)}</li>);
      return b.ordered ? <ol>{items}</ol> : <ul>{items}</ul>;
    }
    case 'table': return (
      <table className={b.head.length === 2 ? 'keys' : ''}>
        <thead><tr>{b.head.map((c, i) => <th key={i}>{c}</th>)}</tr></thead>
        <tbody>{b.rows.map((r, i) => <tr key={i}>{r.map((c, j) => <td key={j}><Text s={c} /></td>)}</tr>)}</tbody>
      </table>
    );
  }
}

/** Hộp không chặn: vừa đọc vừa thao tác được trên tài liệu phía sau */
function GuideDialog({ section, onClose }: { section: string; onClose: () => void }) {
  const parts = useMemo(() => {
    const out: { title: string; body: Block[] }[] = [{ title: 'Giới thiệu', body: [] }];
    for (const b of parseGuide(md)) b.t === 'h' && b.level === 2 ? out.push({ title: b.text.replace(/^\d+\.\s*/, ''), body: [] }) : out[out.length - 1].body.push(b);
    return out;
  }, []);
  const find = (s: string) => Math.max(0, parts.findIndex((x) => x.title === s));
  const [at, setAt] = useState(() => find(section));
  const body = useRef<HTMLDivElement>(null);
  useEffect(() => { body.current?.closest<HTMLElement>('.dlg')?.focus({ preventScroll: true }); }, []);
  useEffect(() => { if (body.current) body.current.scrollTop = 0; }, [at]);
  return (
    <Dialog title="Hướng dẫn sử dụng" width={860} modeless onClose={onClose} footer={<button className="btn primary" onClick={onClose}>Đóng</button>}>
      <div className="guide">
        <nav aria-label="Mục lục hướng dẫn">
          {parts.map((x, i) => <button key={x.title} className={i === at ? 'on' : ''} aria-current={i === at} onClick={() => setAt(i)}>{x.title}</button>)}
        </nav>
        <div className="guide-body" ref={body} tabIndex={0} aria-label={parts[at].title}>
          <h2>{parts[at].title}</h2>
          {parts[at].body.map((b, i) => <View key={at + '-' + i} b={b} />)}
        </div>
      </div>
    </Dialog>
  );
}

export function GuideHost() {
  const [on, setOn] = useState<{ section: string; n: number } | null>(null);
  useEffect(() => {
    const f = (e: Event) => setOn((o) => ({ section: (e as CustomEvent<string>).detail, n: (o?.n ?? 0) + 1 }));
    window.addEventListener('po-guide', f);
    return () => window.removeEventListener('po-guide', f);
  }, []);
  return on ? <GuideDialog key={on.n} section={on.section} onClose={() => setOn(null)} /> : null;
}
