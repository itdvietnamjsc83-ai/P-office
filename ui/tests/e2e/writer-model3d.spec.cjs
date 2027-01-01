/* Mô hình 3D trong Writer: chèn .glb, .stl, .obj; kéo nút giữa để xoay; góc nhìn có sẵn; đổi cỡ không bẹt; hoàn tác; lưu DOCX (am3d kèm ảnh), mở lại xoay tiếp;
   tệp chưa xoay lưu lại giữ nguyên XML; chép dán; tệp hỏng báo lỗi; điện thoại kéo bằng ngón tay. */
const { join } = require('node:path'), { readFileSync, writeFileSync } = require('node:fs'), { execFileSync } = require('node:child_process'), JSZip = require('jszip'), W = require('./lib/wedit.cjs'), { pick } = require('./lib/menu.cjs');
/* khối hộp 2×1×1,5: mỗi mặt một màu (theo đỉnh), GLB tự dựng */
const F = [[[1, 0, 0], [1, .1, .1]], [[-1, 0, 0], [.1, 1, .1]], [[0, 1, 0], [.1, .1, 1]], [[0, -1, 0], [1, 1, .1]], [[0, 0, 1], [1, .1, 1]], [[0, 0, -1], [.1, 1, 1]]], S = [1, .5, .75];
const tris = () => F.flatMap(([n, c]) => { const a = n.findIndex(Boolean), u = (a + 1) % 3, v = (a + 2) % 3, p = (i, j) => { const q = [0, 0, 0]; q[a] = n[a]; q[u] = i * n[a]; q[v] = j; return q.map((x, k) => x * S[k] + 5); }; const q = [p(-1, -1), p(1, -1), p(1, 1), p(-1, 1)]; return [[q[0], q[1], q[2]], [q[0], q[2], q[3]]].map((t) => ({ t, n, c })); });
const glb = () => {
  const T = tris(), pos = T.flatMap((x) => x.t.flat()), nor = T.flatMap((x) => [x.n, x.n, x.n].flat()), col = T.flatMap((x) => [x.c, x.c, x.c].flat()), bin = Buffer.from(new Float32Array([...pos, ...nor, ...col]).buffer), n = T.length * 3, L = n * 12;
  let j = JSON.stringify({ asset: { version: '2.0' }, scene: 0, scenes: [{ nodes: [0] }], nodes: [{ children: [1], translation: [3, 0, 0] }, { mesh: 0, scale: [10, 10, 10] }], meshes: [{ primitives: [{ attributes: { POSITION: 0, NORMAL: 1, COLOR_0: 2 } }] }], accessors: [0, 1, 2].map((i) => ({ bufferView: i, componentType: 5126, count: n, type: 'VEC3' })), bufferViews: [0, 1, 2].map((i) => ({ buffer: 0, byteOffset: i * L, byteLength: L })), buffers: [{ byteLength: bin.length }] }); while (j.length % 4) j += ' ';
  const h = Buffer.alloc(20), b = Buffer.alloc(8); h.writeUInt32LE(0x46546c67, 0); h.writeUInt32LE(2, 4); h.writeUInt32LE(28 + j.length + bin.length, 8); h.writeUInt32LE(j.length, 12); h.writeUInt32LE(0x4e4f534a, 16); b.writeUInt32LE(bin.length, 0); b.writeUInt32LE(0x4e4942, 4); return Buffer.concat([h, Buffer.from(j), b, bin]);
};
const stl = () => { const T = tris(), b = Buffer.alloc(84 + T.length * 50); b.writeUInt32LE(T.length, 80); T.forEach((x, i) => x.t.flat().forEach((v, k) => b.writeFloatLE(v, 84 + i * 50 + 12 + k * 4))); return b; };
const obj = () => { const T = tris(); return Buffer.from(T.flatMap((x) => x.t.map((v) => 'v ' + v.join(' '))).join('\n') + '\n' + T.map((_, i) => `f ${i * 3 + 1} ${i * 3 + 2} ${i * 3 + 3}`).join('\r\n')); };
module.exports = async ({ page, baseURL, expect, step, out, browser }) => {
  page.setDefaultTimeout(8000);
  const H = '.doc-host:not([hidden]) ', M = H + '.body-ed img[data-m3]', doc = join(out, 'm3-0.docx');
  execFileSync('python3', ['-c', `import docx,sys\nd=docx.Document()\nfor i in range(6): d.add_paragraph('Đoạn %d của tài liệu'%i)\nd.save(sys.argv[1])`, doc]);
  const put = async (pg, name, buffer) => { await pg.locator('input[type=file][accept=".glb,.stl,.obj"]').last().setInputFiles({ name, mimeType: 'application/octet-stream', buffer }); };
  /** màu xuất hiện trong ảnh: tỉ lệ điểm ảnh theo từng sắc mạnh, và khung bao của mô hình trong ảnh */
  const look = (pg, i = 0) => pg.locator(M).nth(i).evaluate(async (im) => { await im.decode(); const c = document.createElement('canvas'); c.width = im.naturalWidth; c.height = im.naturalHeight; const g = c.getContext('2d'); g.drawImage(im, 0, 0); const d = g.getImageData(0, 0, c.width, c.height).data, n = {}; let x0 = 1e9, x1 = 0, y0 = 1e9, y1 = 0, all = 0;
    for (let p = 0; p < d.length; p += 4) if (d[p + 3] > 200) { all++; const mx = Math.max(d[p], d[p + 1], d[p + 2]), k = [d[p], d[p + 1], d[p + 2]].map((v) => (v > mx * 0.7 ? 1 : 0)).join(''); n[k] = (n[k] ?? 0) + 1; const q = p / 4, x = q % c.width, y = (q / c.width) | 0; x0 = Math.min(x0, x); x1 = Math.max(x1, x); y0 = Math.min(y0, y); y1 = Math.max(y1, y); }
    return { faces: Object.keys(n).filter((k) => n[k] > all * 0.03).sort().join(), w: (x1 - x0) / c.width, h: (y1 - y0) / c.height, ar: (x1 - x0) / (y1 - y0) }; });
  const sel = async (i = 0) => { await page.locator(M).nth(i).evaluate((e) => e.scrollIntoView({ block: 'center' })); await page.waitForTimeout(100); const b = await page.locator(M).nth(i).boundingBox(); await page.mouse.click(b.x + 12, b.y + 12); await page.locator('.m3-knob').waitFor(); };
  const spin = async (dx, dy) => { const k = await page.locator('.m3-knob').boundingBox(), x = k.x + k.width / 2, y = k.y + k.height / 2; await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 3 }); await page.mouse.move(x + dx, y + dy, { steps: 3 }); };
  const v = () => page.locator(M).first().getAttribute('data-m3v');

  await W.openDocx(page, baseURL, doc, /Đoạn 5/); await W.caretAt(page, /^Đoạn 2/, 'end');
  await step('Chèn .glb: thấy ba mặt (phải, trên, trước), được chọn ngay, có nút xoay', async () => {
    await page.locator('.rb-tab, .tab', { hasText: /^Chèn$/ }).first().click(); expect.ok(await page.locator('button', { hasText: /^Mô hình 3D$/ }).first().isEnabled());
    await put(page, 'tủ thiết bị.glb', glb()); await page.locator('.m3-knob').waitFor();
    const a = await look(page); expect.equal(a.faces, '001,100,101', JSON.stringify(a)); expect.ok(a.h > 0.4 && a.h <= 1 && a.w <= 1, JSON.stringify(a));
    expect.equal(await page.locator(M).getAttribute('alt'), 'Mô hình 3D tủ thiết bị');
  });
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-1.png' });
  await step('Kéo nút giữa: hình đổi ngay khi đang kéo, thả ra thành ảnh mới; Esc bỏ; Hoàn tác về góc cũ', async () => {
    const v0 = await v(), s0 = await page.locator(M).getAttribute('src');
    await spin(110, 0); await page.waitForTimeout(150); expect.equal(await page.locator('.m3-live').evaluate((c) => getComputedStyle(c).display), 'block'); await page.keyboard.press('Escape'); await page.mouse.up(); expect.equal(await v(), v0);
    await spin(110, 0); await page.mouse.up(); await W.settle(page, 400); expect.ok((await v()) !== v0 && (await page.locator(M).getAttribute('src')) !== s0);
    const b = await look(page); expect.equal(b.faces, '001,010,101', 'quay 90° thấy mặt trái: ' + JSON.stringify(b));
    expect.equal(await page.locator(M).evaluate((e) => e.style.visibility), '');
    await page.keyboard.press('Control+z'); await W.settle(page, 400); expect.equal(await v(), v0);
  });
  await step('Chuột phải: chỉ lệnh của mô hình; Góc nhìn từ trên xuống, từ sau', async () => {
    const menu = async () => { await sel(); const b = await page.locator(M).boundingBox(); await page.mouse.click(b.x + 12, b.y + 12, { button: 'right' }); };
    await menu(); const t = await page.locator('.pop-menu').first().innerText(); expect.match(t, /^Mô hình 3D[\s\S]*Góc nhìn[\s\S]*Xóa mô hình 3D/i); expect.ok(!/Phông|Đoạn văn|Đổi màu/.test(t), t);
    await pick(page, 'Góc nhìn'); await pick(page, 'Từ trên xuống').catch(() => {}); await W.settle(page, 400); expect.equal((await look(page)).faces, '001');
    await menu(); await pick(page, 'Góc nhìn'); await pick(page, 'Từ phía sau').catch(() => {}); await W.settle(page, 400); expect.equal((await look(page)).faces, '011');
  });
  await step('Kéo rộng khung: mô hình vẽ lại, không bẹt', async () => {
    const a = await look(page); await sel(); const h = await page.locator('.obj-h.br').boundingBox(); await page.mouse.move(h.x + 5, h.y + 5); await page.mouse.down(); await page.mouse.move(h.x + 125, h.y + 5, { steps: 5 }); await page.mouse.up(); await W.settle(page, 600);
    const b = await look(page), box = await page.locator(M).evaluate((e) => [e.offsetWidth / e.offsetHeight, e.naturalWidth / e.naturalHeight]); expect.ok(Math.abs(a.ar - b.ar) < 0.03, `${a.ar} → ${b.ar}`); expect.ok(Math.abs(box[0] - box[1]) < 0.03, box.join());
  });
  let f1;
  await step('Lưu DOCX: am3d đủ phần theo lược đồ, ảnh dự phòng, GLB nguyên vẹn', async () => {
    f1 = await W.saveDocx(page, join(out, 'm3-1.docx')); const z = await JSZip.loadAsync(readFileSync(f1)), x = await z.file('word/document.xml').async('string'), rel = await z.file('word/_rels/document.xml.rels').async('string');
    const id = /<am3d:model3d r:embed="([^"]+)"/.exec(x)?.[1]; expect.ok(id); expect.match(rel, new RegExp(`Id="${id}"[^>]*2017/06/relationships/model3d"[^>]*Target="media/model3d1.glb"|Target="media/model3d1.glb"[^>]*Id="${id}"`)); expect.match(await z.file('[Content_Types].xml').async('string'), /Extension="glb" ContentType="model\/gltf.binary"/);
    expect.ok(glb().equals(await z.file('word/media/model3d1.glb').async('nodebuffer')));
    const kids = await page.evaluate((s) => { const d = new DOMParser().parseFromString(s, 'text/xml'), m = d.getElementsByTagNameNS('*', 'model3d')[0]; return [d.getElementsByTagName('parsererror').length, [...m.children].map((c) => c.localName).join(), [...m.children[2].children].map((c) => c.localName).join(), m.closest('Choice')?.getAttribute('Requires'), d.getElementsByTagNameNS('*', 'Fallback')[0].getElementsByTagNameNS('*', 'blip').length]; }, x);
    expect.deepEqual(kids, [0, 'spPr,camera,trans,raster,objViewport,ambientLight,ptLight,ptLight,ptLight', 'meterPerModelUnit,preTrans,scale,rot,postTrans', 'am3d', 1]);
    expect.match(x, /<am3d:meterPerModelUnit n="500000" d="10000000"\/>/); expect.match(x, /<am3d:rot ax="0" ay="(-?10800000|0)" az="0"\/>|<am3d:rot ax="-?10800000" ay="0" az="-?10800000"\/>/);
  });
  await step('Mở lại: còn xoay được; chưa xoay thì lưu lại giữ nguyên XML; xoay xong lưu đổi góc, không thêm GLB thứ hai', async () => {
    await page.goto('about:blank'); await W.openDocx(page, baseURL, f1, /Đoạn 5/); expect.equal((await look(page)).faces, '011'); expect.equal(await page.locator(M).getAttribute('alt'), 'Mô hình 3D tủ thiết bị');
    const xml = async (f) => { const z = await JSZip.loadAsync(readFileSync(f)); return [/<mc:AlternateContent[\s\S]*?<\/mc:AlternateContent>/.exec(await z.file('word/document.xml').async('string'))?.[0], Object.keys(z.files).filter((n) => n.endsWith('.glb')).length]; };
    await W.caretAt(page, /^Đoạn 5/, 'end'); await page.keyboard.type(' thêm'); const f2 = await W.saveDocx(page, join(out, 'm3-2.docx')), a = await xml(f1), b = await xml(f2);
    const rot = (x) => /<am3d:rot [^>]*>/.exec(x)[0], n = (x) => x.replace(/ xmlns:\w+="[^"]*"/g, ''); expect.equal(n(b[0]), n(a[0]), 'giữ nguyên XML');
    await sel(); await spin(80, 30); await page.mouse.up(); await W.settle(page, 400); const f3 = await W.saveDocx(page, join(out, 'm3-3.docx')), c = await xml(f3); expect.ok(rot(c[0]) !== rot(a[0])); expect.equal(c[1], 1);
    const l = await look(page), vv = await v(); await page.goto('about:blank'); await W.openDocx(page, baseURL, f3, /Đoạn 5/); expect.equal((await look(page)).faces, l.faces); expect.equal(await v(), vv);
  });
  await step('.stl, .obj: chèn được, lưu thành GLB đọc lại được; tệp hỏng, tệp khác loại báo rõ', async () => {
    await W.caretAt(page, /^Đoạn 0/, 'end'); await put(page, 'khối.stl', stl()); await page.locator(M).nth(1).waitFor(); await W.caretAt(page, /^Đoạn 4/, 'end'); await put(page, 'khối.obj', obj()); await page.locator(M).nth(2).waitFor();
    for (const i of [0, 2]) { const q = await look(page, i); expect.ok(q.h > 0.4, JSON.stringify(q)); }
    await put(page, 'hỏng.glb', Buffer.from('không phải mô hình')); await page.getByText('Tệp .glb không đúng dạng.').waitFor(); expect.equal(await page.locator(M).count(), 3);
    const f4 = await W.saveDocx(page, join(out, 'm3-4.docx')), z = await JSZip.loadAsync(readFileSync(f4)); expect.equal(Object.keys(z.files).filter((n) => n.endsWith('.glb')).length, 3);
    await page.goto('about:blank'); await W.openDocx(page, baseURL, f4, /Đoạn 5/); await sel(0); await spin(60, 0); await page.mouse.up(); await W.settle(page, 500); expect.ok((await look(page, 0)).h > 0.4);
  });
  await step('Chép, dán mô hình: bản dán vẫn xoay được', async () => {
    await sel(0); await page.keyboard.press('Control+c'); await W.caretAt(page, /^Đoạn 5/, 'end'); await page.keyboard.press('Control+v'); await W.settle(page, 700); expect.equal(await page.locator(M).count(), 4, (await page.locator(H + '.body-ed img').evaluateAll((l) => l.map((i) => i.outerHTML.replace(/"data:[^"]{40,}"/g, '"…"')))).join('\n')); expect.ok(await page.locator(M).last().getAttribute('data-m3v'));
  });
  await step('Ctrl+X rồi dán: mô hình dời chỗ', async () => {
    await sel(3); await page.keyboard.press('Control+x'); await W.settle(page, 400); expect.equal(await page.locator(M).count(), 3); await W.caretAt(page, /^Đoạn 1/, 'end'); await page.keyboard.press('Control+v'); await W.settle(page, 700); expect.equal(await page.locator(M).count(), 4);
    await page.locator('.m3-knob').waitFor({ state: 'detached' }).catch(() => {}); await sel(1); await spin(50, 20); await page.mouse.up(); await W.settle(page, 500); expect.ok((await look(page, 1)).h > 0.4);
  });
  // WebKit không có cổng CDP để giả ngón tay
  if (page.context().browser().browserType().name() === 'chromium') await step('Điện thoại: kéo nút bằng ngón tay', async () => {
    await page.goto('about:blank'); await page.setViewportSize({ width: 390, height: 844 }); await W.openDocx(page, baseURL + '?ff=phone', f1, /Đoạn 5/);
    const b = await page.locator(M).boundingBox(), v0 = await v(); const cdp = await page.context().newCDPSession(page), t = (type, x, y) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: type === 'touchEnd' ? [] : [{ x, y }] });
    await t('touchStart', b.x + 8, b.y + 8); await t('touchEnd'); await page.locator('.m3-knob').waitFor(); await page.waitForTimeout(500); if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-2.png' });
    const k = await page.locator('.m3-knob').boundingBox(), x = k.x + k.width / 2, y = k.y + k.height / 2; await t('touchStart', x, y); for (let i = 1; i <= 5; i++) { await t('touchMove', x + i * 8, y); await page.waitForTimeout(30); } await t('touchEnd'); await W.settle(page, 500); expect.ok((await v()) !== v0, 'chưa xoay');
  });
};
