/* Thay cho react/jsx-runtime (tsconfig jsxImportSource): dịch chữ của phần tử HTML/SVG trước khi giao cho React. Tiếng Việt thì chuyển thẳng, không tốn gì. */
import * as R from 'react/jsx-runtime';
import type { Key, ReactElement } from 'react';
import { lang, t, tKids } from './core';

export const Fragment = R.Fragment;
export type { JSX } from 'react/jsx-runtime';

type P = Record<string, unknown>;

/* chạy cho từng phần tử ở mỗi lần vẽ (lưới Sheet có hàng trăm ô): chỉ xem đúng thuộc tính mà loại thẻ đó dùng, không tạo đối tượng mới khi không có gì để dịch */
function tr(type: unknown, props: P): P {
  if (typeof type !== 'string' && type !== R.Fragment) return props;
  const ti = props.title, la = props['aria-label'], c = props.children;
  const more = type === 'input' || type === 'textarea' ? 'placeholder' : type === 'img' ? 'alt' : type === 'option' || type === 'optgroup' ? 'label' : undefined;
  if (ti === undefined && la === undefined && more === undefined && (c === null || (typeof c !== 'string' && !Array.isArray(c)))) return props;
  if (props.translate === 'no') return props; // chữ của người dùng: giữ cả gợi ý
  let out = props;
  const set = (k: string, v: unknown) => { if (v !== props[k]) { if (out === props) out = { ...props }; out[k] = v; } };
  if (typeof ti === 'string') set('title', t(ti));
  if (typeof la === 'string') set('aria-label', t(la));
  if (more && typeof props[more] === 'string') set(more, t(props[more] as string));
  if (type === 'textarea' || type === 'style' || type === 'script') return out;
  if (typeof c === 'string') {
    const v = t(c);
    if (v !== c) { if (type === 'option' && props.value === undefined) set('value', c); set('children', v); } // mã đọc value: giữ chữ gốc
  } else if (Array.isArray(c)) set('children', tKids(c));
  return out;
}
const wrap = (f: (type: never, props: never, key?: Key) => ReactElement) => (type: unknown, props: P, key?: Key): ReactElement =>
  f(type as never, (lang() === 'vi' ? props : tr(type, props)) as never, key);
export const jsx = wrap(R.jsx as never);
export const jsxs = wrap(R.jsxs as never);
