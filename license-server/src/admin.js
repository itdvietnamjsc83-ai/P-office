/* Trang quản lý mã kích hoạt: một trang tĩnh gọi /admin/api/*. Chữ đen, nền trắng như giao diện P.Office. */
export const ADMIN_HTML = `<!doctype html>
<html lang="vi"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Quản lý giấy phép P.Office</title>
<style>
*{box-sizing:border-box}[hidden]{display:none!important}
body{margin:0;font:15px/1.45 system-ui,-apple-system,"Segoe UI",sans-serif;color:#000;background:#f3f5f7}
header{display:flex;align-items:center;gap:12px;padding:12px 20px;background:#fff;border-bottom:1px solid #c9d1d9}
h1{font-size:18px;margin:0;flex:1}
main{max-width:1180px;margin:0 auto;padding:20px}
.card{background:#fff;border:1px solid #c9d1d9;border-radius:8px;padding:16px;margin-bottom:16px}
form{display:flex;flex-wrap:wrap;gap:12px;align-items:flex-end}
label{display:grid;gap:4px;font-weight:600;font-size:14px}
input{font:inherit;color:#000;padding:8px 10px;border:1px solid #6b7785;border-radius:6px;background:#fff;min-width:0}
input[type=number]{width:96px}
button{font:inherit;color:#000;padding:8px 12px;border:1px solid #6b7785;border-radius:6px;background:#fff;cursor:pointer}
button:hover{background:#eaf2f8}button.main{background:#235c86;border-color:#235c86;color:#fff}button.main:hover{background:#1b4a6d}
:focus-visible{outline:2px solid #235c86;outline-offset:2px}
.wrap{overflow-x:auto}table{width:100%;border-collapse:collapse}
th,td{text-align:left;vertical-align:top;padding:10px 8px;border-bottom:1px solid #dde3e8}th{font-size:14px;white-space:nowrap}
.code{font-family:ui-monospace,Consolas,monospace;white-space:nowrap}
.dev{display:flex;gap:8px;align-items:center;justify-content:space-between;margin-bottom:6px}.dev button{padding:2px 8px}
.act{display:flex;flex-wrap:wrap;gap:6px}.act button{padding:5px 9px}
.st{font-weight:600;white-space:nowrap}.on{color:#0b5d2a}.off{color:#a11212}
#msg{min-height:22px;margin:0 0 12px;font-weight:600}
@media(max-width:640px){main{padding:12px}form label,form input,form button{width:100%}input[type=number]{width:100%}}
</style></head><body>
<header><h1>Quản lý giấy phép P.Office</h1><button id="out" hidden>Đăng xuất</button></header>
<main><p id="msg" role="status"></p>
<section class="card" id="login" hidden><form><label>Mật khẩu quản lý<input name="password" type="password" autocomplete="current-password" required></label><button class="main">Đăng nhập</button></form></section>
<div id="panel" hidden>
<section class="card"><form id="new"><label>Họ tên nhân viên<input name="name" maxlength="80" required></label><label>Email (không bắt buộc)<input name="email" type="email" maxlength="120"></label><label>Số ngày<input name="days" type="number" min="1" max="3650" value="30" required></label><label>Số thiết bị<input name="maxDevices" type="number" min="1" max="20" value="2" required></label><button class="main">Tạo mã</button></form></section>
<section class="card wrap"><table><thead><tr><th>Nhân viên</th><th>Mã kích hoạt</th><th>Trạng thái</th><th>Thiết bị</th><th>Thao tác</th></tr></thead><tbody id="rows"></tbody></table><p id="none" hidden>Chưa có mã nào.</p></section>
</div></main><script src="/admin/app.js"></script></body></html>`;

export const ADMIN_JS = `'use strict';
const $ = (id) => document.getElementById(id);
const MSG = { bad_password: 'Mật khẩu không đúng.', too_many: 'Sai quá nhiều lần. Thử lại sau 15 phút.', signed_out: 'Phiên đã hết, hãy đăng nhập lại.', need_name: 'Hãy nhập họ tên nhân viên.', not_found: 'Mã này không còn.' };
const say = (t) => { $('msg').textContent = t || ''; };
const show = (inside) => { $('login').hidden = inside; $('panel').hidden = !inside; $('out').hidden = !inside; };
async function call(path, data) {
  const r = await fetch('/admin/api/' + path, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(data || {}) });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) { if (j.error === 'signed_out') show(false); throw new Error(MSG[j.error] || 'Máy chủ báo lỗi. Thử lại sau.'); }
  return j;
}
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; return e; };
const day = (t) => new Date(t * 1000).toLocaleDateString('vi-VN', { day: '2-digit', month: '2-digit', year: 'numeric' });
const btn = (text, fn) => { const b = el('button', '', text); b.type = 'button'; b.onclick = async () => { b.disabled = true; try { await fn(); } catch (e) { say(e.message); } b.disabled = false; }; return b; };
const act = (text, path, data, ask, done) => btn(text, async () => { if (ask && !confirm(ask)) return; await call(path, data); await load(); say(done); });
async function copy(code) { try { await navigator.clipboard.writeText(code); say('Đã sao chép mã ' + code + '.'); } catch { say('Mã: ' + code); } }
function row(l, now) {
  const tr = el('tr'), who = el('td'), code = el('td'), st = el('td'), dv = el('td'), ac = el('td');
  who.append(el('div', '', l.name)); if (l.email) who.append(el('div', '', l.email));
  code.append(el('div', 'code', l.code), btn('Sao chép', () => copy(l.code)));
  const dead = l.expires <= now;
  st.append(el('div', 'st ' + (l.revoked || dead ? 'off' : 'on'), l.revoked ? 'Đã thu hồi' : dead ? 'Hết hạn' : 'Đang dùng được'), el('div', '', 'Hạn ' + day(l.expires)));
  dv.append(el('div', '', l.devices.length + '/' + l.max_devices + ' thiết bị'));
  for (const d of l.devices) {
    const x = el('div', 'dev'); x.append(el('span', '', (d.label || 'Thiết bị') + ' (' + [d.platform, d.version].filter(Boolean).join(' ') + '), dùng gần nhất ' + day(d.last_seen)));
    x.append(act('Gỡ', 'remove-device', { id: l.id, device: d.device }, 'Gỡ thiết bị này? Máy đó chuyển về chế độ xem ở lần kiểm tra tới.', 'Đã gỡ thiết bị.')); dv.append(x);
  }
  const a = el('div', 'act');
  a.append(btn('Gia hạn…', async () => { const n = prompt('Gia hạn thêm bao nhiêu ngày?', '30'); if (n === null) return; if (!(+n >= 1)) return say('Số ngày phải từ 1 trở lên.'); await call('extend', { id: l.id, days: +n }); await load(); say('Đã gia hạn cho ' + l.name + '.'); }));
  a.append(btn('Số thiết bị…', async () => { const n = prompt('Số thiết bị tối đa cho mã này?', String(l.max_devices)); if (n === null) return; if (!(+n >= 1)) return say('Số thiết bị phải từ 1 trở lên.'); await call('devices', { id: l.id, maxDevices: +n }); await load(); say('Đã đổi số thiết bị.'); }));
  a.append(l.revoked ? act('Khôi phục', 'restore', { id: l.id }, '', 'Đã khôi phục mã của ' + l.name + '.') : act('Thu hồi', 'revoke', { id: l.id }, 'Thu hồi mã của ' + l.name + '? Các máy đang dùng chuyển về chế độ xem ở lần kiểm tra tới.', 'Đã thu hồi mã của ' + l.name + '.'));
  a.append(act('Xóa', 'delete', { id: l.id }, 'Xóa hẳn mã của ' + l.name + '? Không khôi phục được.', 'Đã xóa mã.'));
  ac.append(a); tr.append(who, code, st, dv, ac); return tr;
}
async function load() { const r = await call('list'); $('rows').replaceChildren(...r.licenses.map((l) => row(l, r.now))); $('none').hidden = r.licenses.length > 0; show(true); }
$('login').querySelector('form').onsubmit = async (e) => { e.preventDefault(); const f = e.target; try { await call('login', { password: f.password.value }); f.reset(); say(''); await load(); } catch (x) { say(x.message); } };
$('new').onsubmit = async (e) => { e.preventDefault(); const f = e.target; try { const r = await call('create', Object.fromEntries(new FormData(f))); f.reset(); await load(); await copy(r.code); } catch (x) { say(x.message); } };
$('out').onclick = async () => { await call('logout').catch(() => 0); show(false); say('Đã đăng xuất.'); };
load().catch((e) => { show(false); if (e.message !== MSG.signed_out) say(e.message); });
`;
