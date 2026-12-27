// Thử máy chủ đang chạy sau khi triển khai: tạo một mã tạm, kích hoạt, thu hồi, rồi xóa. Nhật ký công khai nên không in mã, giấy phép hay cookie.
import assert from 'node:assert/strict';
const [url] = process.argv.slice(2), dev = (c) => c.repeat(32);
const post = async (path, data, cookie) => {
  const r = await fetch(url + path, { method: 'POST', body: JSON.stringify(data ?? {}), headers: { 'content-type': 'application/json', ...(cookie && { cookie }) } });
  return { status: r.status, body: await r.json(), cookie: r.headers.get('set-cookie')?.split(';')[0] };
};
const ok = (cond, what) => { assert.ok(cond, what); console.log(`✓ ${what}`); };

const { key } = await (await fetch(url + '/api/key')).json();
const pub = await crypto.subtle.importKey('raw', Buffer.from(key, 'base64'), 'Ed25519', false, ['verify']);
ok((await fetch(url + '/admin')).status === 200, 'Trang quản lý mở được');
ok((await post('/admin/api/list')).status === 401, 'Chưa đăng nhập thì không xem được danh sách mã');
// mật khẩu mới đặt có thể chậm vài giây mới tới nơi
let login; for (let i = 0; i < 5; i++) { login = await post('/admin/api/login', { password: process.env.ADMIN_PASSWORD }); if (login.status === 200) break; await new Promise((r) => setTimeout(r, 5000)); }
ok(login.status === 200, 'Đăng nhập bằng mật khẩu quản lý');
const adm = (p, d) => post('/admin/api/' + p, d, login.cookie);
const made = await adm('create', { name: 'Thử sau triển khai', days: 1, maxDevices: 1 });
ok(made.status === 200, 'Tạo mã');
const { id, code } = made.body;
try {
  const a = await post('/api/activate', { code, device: dev('a'), platform: 'smoke' });
  const [h, s] = (a.body.token ?? '.').split('.');
  ok(a.status === 200 && await crypto.subtle.verify('Ed25519', pub, Buffer.from(s, 'base64url'), Buffer.from(h)), 'Kích hoạt, chữ ký đúng khóa công khai');
  ok((await post('/api/activate', { code, device: dev('b') })).body.error === 'device_limit', 'Quá số thiết bị thì từ chối');
  const again = () => post('/api/refresh', { token: a.body.token, device: dev('a') });
  ok((await again()).status === 200, 'Kiểm tra lại giấy phép');
  await adm('revoke', { id });
  ok((await again()).body.error === 'revoked', 'Thu hồi có hiệu lực ngay ở lần kiểm tra lại');
} finally { ok((await adm('delete', { id })).status === 200, 'Xóa mã tạm'); }
