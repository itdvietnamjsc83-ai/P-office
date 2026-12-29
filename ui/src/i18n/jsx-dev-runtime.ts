/* Bản dùng khi chạy npm run dev: cùng cách dịch, bỏ thông tin gỡ lỗi. */
import { jsx, jsxs, Fragment } from './jsx-runtime';
import type { Key } from 'react';
export { Fragment };
export type { JSX } from './jsx-runtime';
export const jsxDEV = (type: unknown, props: Record<string, unknown>, key: Key | undefined, isStatic: boolean) => (isStatic ? jsxs : jsx)(type, props, key);
