/* Máy chủ cấp phép P.Office (Cloudflare Worker + D1).
   - POST /api/activate {code, device, deviceName, platform, version} → {token, …}
   - POST /api/refresh  {token, device, version}                      → {token, …}
   - GET /api/key → khóa công khai của máy chủ
   - /admin: trang quản lý mã (mật khẩu ADMIN_PASSWORD).
   Giấy phép = base64url(JSON) + "." + base64url(chữ ký Ed25519 của phần trước dấu chấm). */
import { ADMIN_HTML, ADMIN_JS } from './admin.js';

const DAY = 86400;
/** hỏi lại máy chủ mỗi ngày (thu hồi có hiệu lực trong một ngày khi máy có mạng); ngoại tuyến tối đa 14 ngày */
const CHECK = DAY, OFFLINE = 14 * DAY;
const DEFAULT_DAYS = 30, DEFAULT_DEVICES = 2;
const SESSION = 8 * 3600;
const FAIL_WINDOW = 900, FAIL_MAX = 10;
/** không có I, L, O, U để đọc qua điện thoại không nhầm */
const ALPHA = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';

const enc = new TextEncoder(), dec = new TextDecoder();
const now = () => Math.floor(Date.now() / 1000);
const b64u = (b) => btoa(String.fromCharCode(...new Uint8Array(b))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const unb64 = (s) => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/')), (c) => c.charCodeAt(0));
const randomCode = () => Array.from(crypto.getRandomValues(new Uint8Array(20)), (x) => ALPHA[x & 31]).join('');
const showCode = (c) => c.match(/.{5}/g).join('-');
/** mã người dùng gõ: bỏ dấu cách, gạch; O → 0, I và L → 1 */
export const cleanCode = (s) => String(s ?? '').toUpperCase().replace(/O/g, '0').replace(/[IL]/g, '1').replace(/[^0-9A-Z]/g, '');
const text = (v, max) => String(v ?? '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
const int = (v, min, max, dflt) => { const n = Math.floor(Number(v)); return v === undefined || v === null || v === '' || !Number.isFinite(n) ? dflt : Math.min(max, Math.max(min, n)); };

class ApiError extends Error { constructor(status, code) { super(code); this.status = status; this.code = code; } }
const json = (data, status = 200, headers = {}) => new Response(JSON.stringify(data), { status, headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', ...headers } });
const CORS = { 'access-control-allow-origin': '*', 'access-control-allow-methods': 'POST, OPTIONS', 'access-control-allow-headers': 'content-type', 'access-control-max-age': '86400' };

async function body(req) {
  const s = await req.text();
  if (s.length > 8192) throw new ApiError(413, 'bad_request');
  try { const v = JSON.parse(s); if (v && typeof v === 'object') return v; } catch { /* báo lỗi bên dưới */ }
  throw new ApiError(400, 'bad_request');
}

/* ---------- giấy phép ký số ---------- */
const signingKey = (env) => crypto.subtle.importKey('pkcs8', unb64(env.SIGNING_KEY), 'Ed25519', true, ['sign']);
async function verifyKey(env) {
  const { kty, crv, x } = await crypto.subtle.exportKey('jwk', await signingKey(env));
  return crypto.subtle.importKey('jwk', { kty, crv, x }, 'Ed25519', false, ['verify']);
}
/** khóa công khai (base64) để đưa vào ui/src-tauri/license.conf */
const publicKey = async (env) => btoa(String.fromCharCode(...unb64((await crypto.subtle.exportKey('jwk', await signingKey(env))).x)));
async function issue(env, lic, device) {
  const t = now();
  const payload = { v: 1, lic: lic.id, name: lic.name, dev: device, iat: t, exp: lic.expires, chk: CHECK, off: OFFLINE };
  const head = b64u(enc.encode(JSON.stringify(payload)));
  const sig = await crypto.subtle.sign('Ed25519', await signingKey(env), enc.encode(head));
  const used = await env.DB.prepare('SELECT COUNT(*) AS n FROM devices WHERE license_id = ?').bind(lic.id).first('n');
  return { token: `${head}.${b64u(sig)}`, name: lic.name, expires: lic.expires, devices: used, maxDevices: lic.max_devices };
}
async function readToken(env, token) {
  const [head, sig, more] = String(token ?? '').split('.');
  if (!head || !sig || more !== undefined) throw new ApiError(400, 'bad_token');
  try {
    if (await crypto.subtle.verify('Ed25519', await verifyKey(env), unb64(sig), enc.encode(head))) return JSON.parse(dec.decode(unb64(head)));
  } catch { /* không phải giấy phép */ }
  throw new ApiError(400, 'bad_token');
}
function usable(lic) {
  if (!lic) throw new ApiError(404, 'unknown_code');
  if (lic.revoked) throw new ApiError(403, 'revoked');
  if (lic.expires <= now()) throw new ApiError(403, 'expired');
}
const deviceId = (v) => { const s = String(v ?? ''); if (!/^[0-9a-f]{32,64}$/.test(s)) throw new ApiError(400, 'bad_request'); return s; };

async function activate(env, b, ip) {
  const device = deviceId(b.device);
  await checkRate(env, ip);
  const lic = await env.DB.prepare('SELECT * FROM licenses WHERE code = ?').bind(cleanCode(b.code)).first();
  if (!lic) await noteFailure(env, ip);
  usable(lic);
  const t = now(), info = [text(b.deviceName, 80), text(b.platform, 20), text(b.version, 20)];
  const known = await env.DB.prepare('UPDATE devices SET label = ?, platform = ?, version = ?, last_seen = ? WHERE license_id = ? AND device = ?').bind(...info, t, lic.id, device).run();
  if (!known.meta.changes) {
    // đếm và thêm trong một câu lệnh: hai máy kích hoạt cùng lúc không vượt số thiết bị
    const add = await env.DB.prepare('INSERT INTO devices (license_id, device, label, platform, version, first_seen, last_seen) SELECT ?, ?, ?, ?, ?, ?, ? WHERE (SELECT COUNT(*) FROM devices WHERE license_id = ?) < ?')
      .bind(lic.id, device, ...info, t, t, lic.id, lic.max_devices).run();
    if (!add.meta.changes) throw new ApiError(403, 'device_limit');
  }
  return issue(env, lic, device);
}
async function refresh(env, b) {
  const device = deviceId(b.device), p = await readToken(env, b.token);
  if (p.dev !== device) throw new ApiError(403, 'device_removed');
  const lic = await env.DB.prepare('SELECT * FROM licenses WHERE id = ?').bind(p.lic).first();
  if (!lic) throw new ApiError(403, 'revoked');
  usable(lic);
  const r = await env.DB.prepare('UPDATE devices SET last_seen = ?, version = ? WHERE license_id = ? AND device = ?').bind(now(), text(b.version, 20), lic.id, device).run();
  if (!r.meta.changes) throw new ApiError(403, 'device_removed');
  return issue(env, lic, device);
}

/* ---------- chặn thử sai liên tục ---------- */
async function checkRate(env, ip) {
  const n = await env.DB.prepare('SELECT COUNT(*) AS n FROM failures WHERE ip = ? AND at > ?').bind(ip, now() - FAIL_WINDOW).first('n');
  if (n >= FAIL_MAX) throw new ApiError(429, 'too_many');
}
async function noteFailure(env, ip) {
  await env.DB.batch([
    env.DB.prepare('DELETE FROM failures WHERE at <= ?').bind(now() - FAIL_WINDOW),
    env.DB.prepare('INSERT INTO failures (ip, at) VALUES (?, ?)').bind(ip, now()),
  ]);
}

/* ---------- trang quản lý ---------- */
const sha = async (s) => new Uint8Array(await crypto.subtle.digest('SHA-256', enc.encode(s)));
const same = (a, b) => { let d = a.length ^ b.length; for (let i = 0; i < a.length; i++) d |= a[i] ^ b[i]; return d === 0; };
/** khóa phiên lấy từ mật khẩu và khóa ký: đổi mật khẩu thì mọi phiên cũ hết hiệu lực */
async function mac(env, s) {
  const k = await crypto.subtle.importKey('raw', await sha(`po-admin:${env.ADMIN_PASSWORD}:${env.SIGNING_KEY}`), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  return b64u(await crypto.subtle.sign('HMAC', k, enc.encode(s)));
}
async function signedIn(env, req) {
  const c = /(?:^|;\s*)po_admin=(\d+)\.([\w-]+)/.exec(req.headers.get('cookie') ?? '');
  return !!c && +c[1] > now() && same(await sha(c[2]), await sha(await mac(env, c[1])));
}
const cookie = (v, age) => `po_admin=${v}; Path=/admin; HttpOnly; Secure; SameSite=Strict; Max-Age=${age}`;

const LIST = 'SELECT * FROM licenses ORDER BY created DESC, name';
async function admin(env, path, req, ip) {
  // trang khác không gọi được: cookie SameSite=Strict và nguồn gọi phải trùng
  const origin = req.headers.get('origin');
  if (origin && origin !== new URL(req.url).origin) throw new ApiError(403, 'forbidden');
  if (path === 'login') {
    await checkRate(env, ip);
    const b = await body(req);
    if (!same(await sha(String(b.password ?? '')), await sha(env.ADMIN_PASSWORD))) { await noteFailure(env, ip); throw new ApiError(401, 'bad_password'); }
    const until = String(now() + SESSION);
    return json({ ok: true }, 200, { 'set-cookie': cookie(`${until}.${await mac(env, until)}`, SESSION) });
  }
  if (path === 'logout') return json({ ok: true }, 200, { 'set-cookie': cookie('', 0) });
  if (!(await signedIn(env, req))) throw new ApiError(401, 'signed_out');
  if (path === 'list') {
    const [l, d] = await env.DB.batch([env.DB.prepare(LIST), env.DB.prepare('SELECT * FROM devices ORDER BY first_seen')]);
    return json({ now: now(), licenses: l.results.map((x) => ({ ...x, code: showCode(x.code), devices: d.results.filter((y) => y.license_id === x.id) })) });
  }
  const b = await body(req);
  if (path === 'create') {
    const name = text(b.name, 80); if (!name) throw new ApiError(400, 'need_name');
    const id = crypto.randomUUID(), code = randomCode(), t = now();
    await env.DB.prepare('INSERT INTO licenses (id, code, name, email, max_devices, created, expires) VALUES (?, ?, ?, ?, ?, ?, ?)')
      .bind(id, code, name, text(b.email, 120), int(b.maxDevices, 1, 20, DEFAULT_DEVICES), t, t + int(b.days, 1, 3650, DEFAULT_DAYS) * DAY).run();
    return json({ id, code: showCode(code) });
  }
  const lic = await env.DB.prepare('SELECT * FROM licenses WHERE id = ?').bind(String(b.id ?? '')).first();
  if (!lic) throw new ApiError(404, 'not_found');
  const run = (sql, ...a) => env.DB.prepare(sql).bind(...a).run();
  if (path === 'extend') await run('UPDATE licenses SET expires = ? WHERE id = ?', Math.max(lic.expires, now()) + int(b.days, 1, 3650, DEFAULT_DAYS) * DAY, lic.id);
  else if (path === 'devices') await run('UPDATE licenses SET max_devices = ? WHERE id = ?', int(b.maxDevices, 1, 20, lic.max_devices), lic.id);
  else if (path === 'revoke') await run('UPDATE licenses SET revoked = 1 WHERE id = ?', lic.id);
  else if (path === 'restore') await run('UPDATE licenses SET revoked = 0 WHERE id = ?', lic.id);
  else if (path === 'remove-device') await run('DELETE FROM devices WHERE license_id = ? AND device = ?', lic.id, String(b.device ?? ''));
  else if (path === 'delete') await env.DB.batch([env.DB.prepare('DELETE FROM devices WHERE license_id = ?').bind(lic.id), env.DB.prepare('DELETE FROM licenses WHERE id = ?').bind(lic.id)]);
  else throw new ApiError(404, 'not_found');
  return json({ ok: true });
}

const PAGE = {
  'cache-control': 'no-store', 'x-content-type-options': 'nosniff', 'referrer-policy': 'no-referrer',
  'content-security-policy': "default-src 'none'; script-src 'self'; style-src 'unsafe-inline'; connect-src 'self'; form-action 'none'; base-uri 'none'; frame-ancestors 'none'",
};

export default {
  async fetch(req, env) {
    const path = new URL(req.url).pathname, api = path.startsWith('/api/');
    const ip = req.headers.get('cf-connecting-ip') ?? 'local';
    try {
      if (api && req.method === 'OPTIONS') return new Response(null, { status: 204, headers: CORS });
      if (req.method === 'POST') {
        if (path === '/api/activate') return json(await activate(env, await body(req), ip), 200, CORS);
        if (path === '/api/refresh') return json(await refresh(env, await body(req)), 200, CORS);
        if (path.startsWith('/admin/api/')) return await admin(env, path.slice(11), req, ip);
      }
      if (req.method === 'GET' && path === '/api/key') return json({ key: await publicKey(env) }, 200, CORS);
      if (req.method === 'GET' && path === '/admin') return new Response(ADMIN_HTML, { headers: { ...PAGE, 'content-type': 'text/html; charset=utf-8' } });
      if (req.method === 'GET' && path === '/admin/app.js') return new Response(ADMIN_JS, { headers: { ...PAGE, 'content-type': 'text/javascript; charset=utf-8' } });
      return json({ error: 'not_found' }, 404, api ? CORS : {});
    } catch (e) {
      const known = e instanceof ApiError;
      if (!known) console.error(e);
      return json({ error: known ? e.code : 'server_error' }, known ? e.status : 500, api ? CORS : {});
    }
  },
};
