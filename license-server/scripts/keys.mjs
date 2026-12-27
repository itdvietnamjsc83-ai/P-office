// Tạo cặp khóa ký giấy phép. Khóa riêng chỉ đưa vào máy chủ; khóa công khai đưa vào bản dựng ứng dụng.
const { privateKey, publicKey } = await crypto.subtle.generateKey('Ed25519', true, ['sign', 'verify']);
const b64 = (b) => Buffer.from(b).toString('base64');
console.log('SIGNING_KEY (bí mật, dán vào "npx wrangler secret put SIGNING_KEY"):');
console.log(b64(await crypto.subtle.exportKey('pkcs8', privateKey)));
console.log('\nPO_LICENSE_PUBKEY (công khai, dùng khi dựng ứng dụng):');
console.log(b64(await crypto.subtle.exportKey('raw', publicKey)));
