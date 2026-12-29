/* Đánh dấu chữ của người dùng (giá trị ô, đề mục, tên tệp, nhận xét…) để giao diện tiếng Anh không dịch nhầm.
   raw() dùng cho phần tử con, rawA() cho thuộc tính (title, aria-label…). Tiếng Việt thì trả nguyên, không tốn gì. */
import { Fragment, jsx } from 'react/jsx-runtime';
import type { ReactNode } from 'react';
import { lang, maybe } from './core';

export const raw = (s: ReactNode): ReactNode => (lang() === 'vi' || typeof s !== 'string' || !maybe(s) ? s : jsx(Fragment, { children: s }));
// jsx-runtime chỉ dịch thuộc tính kiểu string; đối tượng String thì React vẫn ghi ra đúng chữ
export const rawA = (s: string | undefined): string | undefined => (lang() === 'vi' || !s || !maybe(s) ? s : (new String(s) as unknown as string));
