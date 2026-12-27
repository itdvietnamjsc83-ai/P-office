import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { Tab } from '../../src/shell/types';

const T = Math.floor(Date.now() / 1000);
const base = { required: true, canWrite: false, state: 'none', name: '', expires: 0, stale: false, device: 'd'.repeat(32), deviceName: 'May', platform: 'linux', url: 'https://lic.test/', token: '' };
const good = { ...base, canWrite: true, state: 'ok', name: 'Ánh', expires: T + 30 * 86400, token: 'cu.ky' };
const cmd = vi.fn();
let shell: Record<string, unknown>;
const server = (status: number, body: object) => vi.stubGlobal('fetch', vi.fn(async () => new Response(JSON.stringify(body), { status })));

async function boot(state: Record<string, unknown>) {
  vi.resetModules(); localStorage.clear(); shell = state; cmd.mockReset();
  cmd.mockImplementation(async (c: string) => { if (c === 'license_install') shell = { ...good, token: 'moi.ky' }; if (c === 'license_clear') shell = { ...base }; return shell; });
  (window as unknown as { __TAURI__: unknown }).__TAURI__ = { core: { invoke: cmd } };
  const m = await import('../../src/shell/license'); await m.startLicense(); return m;
}
beforeEach(() => { vi.useFakeTimers({ toFake: ['setInterval'] }); });
afterEach(() => { vi.useRealTimers(); vi.unstubAllGlobals(); delete (window as unknown as { __TAURI__?: unknown }).__TAURI__; });

describe('giấy phép', () => {
  it('bản web và bản dựng không đặt khóa: sửa bình thường', async () => {
    vi.resetModules(); const web = await import('../../src/shell/license'); await web.startLicense(); expect(web.viewOnly()).toBe(false);
    const dev = await boot({ ...good, required: false }); expect(dev.viewOnly()).toBe(false);
    const old = await boot(null as never); expect(old.viewOnly()).toBe(false); // vỏ không có lệnh giấy phép
  });
  it('chưa có giấy phép: chỉ xem, không ghi tệp; kích hoạt xong thì sửa được', async () => {
    const m = await boot(base); expect(m.viewOnly()).toBe(true);
    const { saveFile } = await import('../../src/shell/files');
    expect(await saveFile(new Uint8Array([1]), 'a.docx', [])).toBeNull();
    server(200, { token: 'moi.ky', devices: 1, maxDevices: 2 });
    expect(await m.activate('ABCDE')).toEqual({ devices: 1, maxDevices: 2 });
    expect(cmd).toHaveBeenCalledWith('license_install', { token: 'moi.ky' }); expect(m.viewOnly()).toBe(false);
  });
  it('lỗi của máy chủ hiện câu dễ hiểu, không đổi giấy phép', async () => {
    const m = await boot(base);
    server(403, { error: 'device_limit' }); await expect(m.activate('X')).rejects.toThrow('đủ số thiết bị');
    vi.stubGlobal('fetch', vi.fn(async () => { throw new TypeError('x'); })); await expect(m.activate('X')).rejects.toThrow('Không kết nối được');
    expect(cmd).not.toHaveBeenCalledWith('license_install', expect.anything());
  });
  it('hỏi lại: bị thu hồi thì bỏ giấy phép, mất mạng hoặc máy chủ lỗi thì giữ', async () => {
    const m = await boot(good);
    server(500, { error: 'server_error' }); expect(await m.recheck()).toContain('đang lỗi'); expect(m.viewOnly()).toBe(false);
    vi.stubGlobal('fetch', vi.fn(async () => { throw new TypeError('x'); })); await m.recheck(); expect(m.viewOnly()).toBe(false);
    server(403, { error: 'revoked' }); await m.recheck(); expect(m.viewOnly()).toBe(true);
    expect(m.whyLocked(shell as never)).toContain('thu hồi');
  });
  it('tới hạn hỏi lại thì tự hỏi lại khi khởi động', async () => {
    server(200, { token: 'moi.ky', devices: 1, maxDevices: 2 }); await boot({ ...good, stale: true });
    await vi.waitFor(() => expect(cmd).toHaveBeenCalledWith('license_install', { token: 'moi.ky' }));
  });
});

describe('chế độ xem', () => {
  const key = (k: string, code: string, mod = '') => ({ key: k, code, ctrlKey: mod.includes('c'), metaKey: false, shiftKey: mod.includes('s'), altKey: mod.includes('a') });
  it('phím đi lại, chép, tìm, in được; phím sửa bị chặn', async () => {
    const { isViewKey } = await import('../../src/shell/license');
    for (const k of [key('ArrowDown', 'ArrowDown'), key('ArrowDown', 'ArrowDown', 's'), key('PageDown', 'PageDown'), key('c', 'KeyC', 'c'), key('a', 'KeyA', 'c'), key('f', 'KeyF', 'c'), key('p', 'KeyP', 'c'), key('s', 'KeyS', 'c'), key('F5', 'F5'), key('Escape', 'Escape')]) expect(isViewKey(k, false), k.key).toBe(true);
    for (const k of [key('x', 'KeyX'), key('Enter', 'Enter'), key('Backspace', 'Backspace'), key('Delete', 'Delete'), key(' ', 'Space'), key('v', 'KeyV', 'c'), key('x', 'KeyX', 'c'), key('b', 'KeyB', 'c'), key('z', 'KeyZ', 'c'), key('h', 'KeyH', 'c'), key('F2', 'F2'), key('F4', 'F4'), key('F9', 'F9'), key('ArrowUp', 'ArrowUp', 'as')]) { expect(isViewKey(k, false), k.key).toBe(false); expect(isViewKey(k, true) && k.key !== 'Enter', k.key).toBe(false); }
    expect(isViewKey(key('Enter', 'Enter'), true)).toBe(true); expect(isViewKey(key('Tab', 'Tab'), true)).toBe(true);
  });
  it('thanh lệnh: lệnh sửa mờ và không chạy, lệnh xem còn dùng; mục Thay thế trong menu Tìm mờ', async () => {
    const { viewTabs } = await import('../../src/shell/license'); const run = vi.fn();
    const tabs = [{ id: 'home', label: 'x', keytip: 'x', groups: [{ id: 'g', label: 'g', launcher: run, items: [
      { type: 'big', cmd: { id: 'paste', label: 'Dán', onClick: run, menu: [{ label: 'Dán chữ', onClick: run }] } },
      { type: 'big', cmd: { id: 'find', label: 'Tìm', onClick: run, menu: () => [{ label: 'Tìm…', onClick: run }, { label: 'Thay thế…', onClick: run }] } },
      { type: 'gallery', entries: [{ label: 'k', onClick: run }], more: () => [] }] }] }] as unknown as Tab[];
    const g = viewTabs(tabs, 'sheet')[0].groups[0]; const [p, f, gal] = g.items as any[];
    expect(p.cmd).toMatchObject({ disabled: true, lock: true, menu: [] }); expect(p.cmd.onClick).toBeUndefined(); expect(g.launcher).toBeUndefined();
    expect(f.cmd.onClick).toBe(run); expect(f.cmd.menu().map((x: any) => !!x.disabled)).toEqual([false, true]); expect(gal.entries[0].onClick).toBeUndefined();
  });
  it('menu chuột phải chỉ còn chép, chọn, xem', async () => {
    const { viewItems } = await import('../../src/shell/license');
    expect(viewItems([{ label: 'Cắt' }, { label: 'Sao chép' }, { label: 'Sao chép định dạng' }, { sep: true }, { label: 'Dán' }, { label: 'Xóa hàng' }, { label: 'Chọn tất cả' }]).map((x) => x.label)).toEqual(['Sao chép', 'Chọn tất cả']);
  });
  it('mã gõ hoặc dán được chia nhóm 5 ký tự', async () => {
    const { formatCode } = await import('../../src/shell/LicenseUi'); expect(formatCode(' abcde 12345-fghjk xyz')).toBe('ABCDE-12345-FGHJK-XYZ');
  });
});
