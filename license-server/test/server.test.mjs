import test from 'node:test';
import assert from 'node:assert/strict';
import worker, { cleanCode } from '../src/index.js';
import { d1 } from './d1.mjs';

const kp = await crypto.subtle.generateKey('Ed25519', true, ['sign', 'verify']);
const SIGNING_KEY = Buffer.from(await crypto.subtle.exportKey('pkcs8', kp.privateKey)).toString('base64');
const U = 'https://lic.test', dev = (c) => c.repeat(32);

async function setup() {
  const env = { DB: d1(), ADMIN_PASSWORD: 'mat-khau-thu', SIGNING_KEY };
  const post = async (path, data, headers = {}) => { const r = await worker.fetch(new Request(U + path, { method: 'POST', body: JSON.stringify(data ?? {}), headers }), env); return { status: r.status, body: await r.json(), headers: r.headers }; };
  const cookie = (await post('/admin/api/login', { password: 'mat-khau-thu' })).headers.get('set-cookie').split(';')[0];
  const adm = async (p, d) => post('/admin/api/' + p, d, { cookie });
  return { env, post, adm };
}
const payload = (t) => JSON.parse(Buffer.from(t.split('.')[0], 'base64url').toString());

test('kích hoạt: giấy phép ký đúng khóa, gắn thiết bị, đủ hạn', async () => {
  const { post, adm } = await setup();
  const { code } = (await adm('create', { name: 'Nguyễn Văn Ánh', days: 30 })).body;
  assert.match(code, /^([0-9A-Z]{5}-){3}[0-9A-Z]{5}$/);
  const r = await post('/api/activate', { code: code.toLowerCase().replaceAll('-', ' '), device: dev('a'), platform: 'windows' });
  assert.equal(r.status, 200); assert.equal(r.headers.get('access-control-allow-origin'), '*');
  const [h, s] = r.body.token.split('.');
  assert.ok(await crypto.subtle.verify('Ed25519', kp.publicKey, Buffer.from(s, 'base64url'), Buffer.from(h)));
  const p = payload(r.body.token);
  assert.equal(p.name, 'Nguyễn Văn Ánh'); assert.equal(p.dev, dev('a')); assert.equal(p.chk, 86400); assert.equal(p.off, 14 * 86400);
  assert.ok(Math.abs(p.exp - p.iat - 30 * 86400) < 5);
});

test('mã sai bị từ chối, sai 10 lần thì khóa tạm', async () => {
  const { post } = await setup();
  for (let i = 0; i < 10; i++) assert.equal((await post('/api/activate', { code: 'SAI', device: dev('a') })).body.error, 'unknown_code');
  assert.equal((await post('/api/activate', { code: 'SAI', device: dev('a') })).status, 429);
});

test('tối đa 2 thiết bị; gỡ một máy thì máy khác vào được, máy bị gỡ mất quyền', async () => {
  const { post, adm } = await setup();
  const { code, id } = (await adm('create', { name: 'A' })).body;
  const a = await post('/api/activate', { code, device: dev('a') }); await post('/api/activate', { code, device: dev('b') });
  assert.equal((await post('/api/activate', { code, device: dev('a') })).status, 200, 'kích hoạt lại cùng máy không tốn thêm chỗ');
  assert.equal((await post('/api/activate', { code, device: dev('c') })).body.error, 'device_limit');
  await adm('remove-device', { id, device: dev('a') });
  assert.equal((await post('/api/activate', { code, device: dev('c') })).status, 200);
  assert.equal((await post('/api/refresh', { token: a.body.token, device: dev('a') })).body.error, 'device_removed');
});

test('hai máy kích hoạt cùng lúc không vượt số thiết bị', async () => {
  const { post, adm } = await setup();
  const { code } = (await adm('create', { name: 'A', maxDevices: 1 })).body;
  const r = await Promise.all(['a', 'b', 'c'].map((c) => post('/api/activate', { code, device: dev(c) })));
  assert.equal(r.filter((x) => x.status === 200).length, 1);
});

test('kiểm tra lại: gia hạn, thu hồi, khôi phục, hết hạn, xóa', async () => {
  const { env, post, adm } = await setup();
  const { code, id } = (await adm('create', { name: 'A' })).body;
  const { token } = (await post('/api/activate', { code, device: dev('a') })).body;
  const again = () => post('/api/refresh', { token, device: dev('a') });
  const e0 = payload(token).exp;
  await adm('extend', { id, days: 10 }); assert.equal(payload((await again()).body.token).exp, e0 + 10 * 86400);
  await adm('revoke', { id }); assert.equal((await again()).body.error, 'revoked');
  await adm('restore', { id }); assert.equal((await again()).status, 200);
  env.DB.raw.exec('UPDATE licenses SET expires = 1000'); assert.equal((await again()).body.error, 'expired');
  await adm('extend', { id, days: 30 }); assert.equal((await again()).status, 200, 'gia hạn mã đã hết hạn tính từ hôm nay');
  await adm('delete', { id }); assert.equal((await again()).body.error, 'revoked');
});

test('giấy phép bị sửa hoặc của máy khác thì không kiểm tra lại được', async () => {
  const { post, adm } = await setup();
  const { code } = (await adm('create', { name: 'A' })).body;
  const { token } = (await post('/api/activate', { code, device: dev('a') })).body;
  const [h, s] = token.split('.');
  const forged = Buffer.from(JSON.stringify({ ...payload(token), exp: 9e9 })).toString('base64url') + '.' + s;
  assert.equal((await post('/api/refresh', { token: forged, device: dev('a') })).body.error, 'bad_token');
  assert.equal((await post('/api/refresh', { token: h, device: dev('a') })).body.error, 'bad_token');
  assert.equal((await post('/api/refresh', { token, device: dev('b') })).body.error, 'device_removed');
});

test('trang quản lý: cần đăng nhập, chặn trang khác gọi, cookie giả', async () => {
  const { env, post, adm } = await setup();
  for (const p of ['list', 'create', 'revoke', 'delete']) assert.equal((await post('/admin/api/' + p, { id: 'x', name: 'x' })).status, 401);
  assert.equal((await post('/admin/api/list', {}, { cookie: 'po_admin=9999999999.gia' })).status, 401);
  assert.equal((await post('/admin/api/login', { password: 'mat-khau-thu' }, { origin: 'https://khac.test' })).status, 403);
  assert.equal((await post('/admin/api/login', { password: 'sai' })).status, 401);
  assert.equal((await adm('create', { name: '  ' })).body.error, 'need_name');
  await adm('create', { name: '<img src=x>' }); assert.equal((await adm('list')).body.licenses[0].name, '<img src=x>');
  const page = await worker.fetch(new Request(U + '/admin'), env);
  assert.equal(page.status, 200); assert.match(page.headers.get('content-security-policy'), /script-src 'self'/);
});

test('mã gõ nhầm chữ dễ lẫn vẫn nhận', () => { assert.equal(cleanCode('o1il-ab'), '0111AB'); });

test('khóa công khai máy chủ trả về đúng cặp với khóa ký, không lộ khóa riêng', async () => {
  const { env } = await setup();
  const r = await (await worker.fetch(new Request(U + '/api/key'), env)).json();
  assert.deepEqual(r, { key: Buffer.from(await crypto.subtle.exportKey('raw', kp.publicKey)).toString('base64') });
});
