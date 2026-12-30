import { expect, it } from 'vitest';
import { noReload } from '../../src/shell/no-reload';
it('chặn tải lại trang và bảng chuột phải của trình duyệt, chừa ô nhập và vùng soạn thảo', () => {
  const on: Record<string, (e: unknown) => void> = {};
  noReload({ addEventListener: (n: string, f: never) => { on[n] = f; }, removeEventListener: () => undefined } as never);
  const key = (key: string, m = {}) => { let p = false; on.keydown({ key, preventDefault: () => { p = true; }, ...m }); return p; };
  expect([key('F5'), key('F5', { ctrlKey: true }), key('r', { ctrlKey: true }), key('R', { metaKey: true, shiftKey: true }), key('ArrowLeft', { altKey: true })]).toEqual([true, true, true, true, true]);
  expect([key('r'), key('F6'), key('ArrowLeft'), key('ArrowLeft', { ctrlKey: true })]).toEqual([false, false, false, false]);
  const menu = (edit: boolean) => { let p = false; on.contextmenu({ target: { closest: () => (edit ? {} : null) }, preventDefault: () => { p = true; } }); return p; };
  expect([menu(false), menu(true)]).toEqual([true, false]);
});
