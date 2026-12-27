// In khóa ký mới (PKCS8, base64) ra stdout để đưa thẳng vào "wrangler secret put SIGNING_KEY"; không ghi ra tệp hay nhật ký
const { privateKey } = await crypto.subtle.generateKey('Ed25519', true, ['sign', 'verify']);
process.stdout.write(Buffer.from(await crypto.subtle.exportKey('pkcs8', privateKey)).toString('base64'));
