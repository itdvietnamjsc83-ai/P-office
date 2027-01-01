// Tạo giấy phép mẫu cho kiểm thử phần lõi (ui/src-tauri/tests): khóa dùng một lần, không liên quan khóa thật
import { writeFileSync } from 'node:fs';
import worker from '../src/index.js';
import { d1 } from '../test/d1.mjs';
const kp = await crypto.subtle.generateKey('Ed25519', true, ['sign', 'verify']);
const env = { DB: d1(), ADMIN_PASSWORD: 'x', SIGNING_KEY: Buffer.from(await crypto.subtle.exportKey('pkcs8', kp.privateKey)).toString('base64') };
env.DB.raw.prepare("INSERT INTO licenses (id, code, name, created, expires) VALUES ('mau', 'MAU', 'Nguyễn Văn Ánh', 0, 4102444800)").run();
const r = await worker.fetch(new Request('https://x/api/activate', { method: 'POST', body: JSON.stringify({ code: 'MAU', device: 'a'.repeat(32) }) }), env);
const out = new URL('../../ui/src-tauri/tests/', import.meta.url);
writeFileSync(new URL('server-token.txt', out), (await r.json()).token + '\n');
writeFileSync(new URL('server-pubkey.txt', out), Buffer.from(await crypto.subtle.exportKey('raw', kp.publicKey)).toString('base64') + '\n');
