/* 31/12/2026 15:35 (S88): SmartArt có sẵn trong tệp Word, Excel, PowerPoint hiện đúng sơ đồ (không còn khung chờ);
   chưa sửa thì lưu nguyên khung SmartArt cùng đủ các phần; đổi cỡ thì ghi thành nhóm hình, mở lại vẫn đủ. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path'), JSZip = require('jszip'), { readFileSync } = require('node:fs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ', at = (n) => page.locator(H).getByText(n, { exact: true }).last(); execFileSync('python3', [join(__dirname, '../fixtures/make_smartart.py'), out]);
  const open = async (f) => { await page.goto('about:blank'); await page.goto(baseURL); const [c] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await c.setFiles(f); await page.waitForTimeout(900); };
  const save = async (n) => { const f = join(out, n), dl = page.waitForEvent('download'); await page.evaluate(() => { delete window.showSaveFilePicker; }); await page.keyboard.press('ControlOrMeta+s'); await (await dl).saveAs(f); return JSZip.loadAsync(readFileSync(f)); };
  const NAMES = ['Khảo sát', 'Lập hồ sơ', 'Trình duyệt'], KIND = { docx: ['word', 'word/document.xml', '.ed .wsh'], xlsx: ['xl', 'xl/drawings/drawing1.xml', '.sheet-objs, .cells'], pptx: ['ppt', 'ppt/slides/slide1.xml', '.slide'] };
  for (const k of ['docx', 'xlsx', 'pptx']) {
    const [dir, part] = KIND[k];
    step(k + ': mở ra thấy đủ ba ô và chữ, không có khung chờ'); await open(join(out, 'smart.' + k));
    for (const n of NAMES) { const b = await at(n).boundingBox(); expect.ok(b && b.width > 20, k + ' thấy ' + n); }
    const bs = []; for (const n of NAMES) bs.push(await at(n).boundingBox());
    expect.ok(bs[0].x < bs[1].x && bs[1].x < bs[2].x && Math.abs(bs[0].y - bs[2].y) < 2, 'ba ô nằm ngang hàng'); await page.screenshot({ path: join(out, `smart-${k}.png`) });
    step(k + ': sửa chỗ khác rồi lưu, SmartArt còn nguyên');
    if (k === 'docx') { await page.locator(H + '.ed p').last().click(); await page.keyboard.press('End'); await page.keyboard.type(' x'); }
    if (k === 'xlsx') { await page.locator(H + 'td[data-a="A2"]').click(); await page.keyboard.type('x'); await page.keyboard.press('Enter'); }
    if (k === 'pptx') { await at('Khảo sát').click(); await page.keyboard.press('ArrowRight'); }
    const z = await save('smart-luu.' + k), x = await z.file(part).async('string'); expect.ok(/dgm:relIds|:relIds/.test(x) && !/grpSp|wgp/.test(x.replace(/<p:(nvGrpSpPr|grpSpPr|cNvGrpSpPr)[^>]*>|<\/p:(nvGrpSpPr|grpSpPr)>/g, '')), k + ' vẫn là SmartArt');
    for (const n of ['data', 'layout', 'quickStyle', 'colors', 'drawing']) expect.ok(z.file(`${dir}/diagrams/${n}1.xml`), k + ' còn ' + n);
    step(k + ': mở lại vẫn thấy sơ đồ'); await open(join(out, 'smart-luu.' + k)); expect.ok(await at('Lập hồ sơ').boundingBox());
  }
  step('kéo góc đổi cỡ: ghi thành nhóm hình, chữ và số hình còn đủ, mở lại đúng cỡ');
  for (const [k, sel, hd] of [['docx', 'Khảo sát', '.obj-h.br'], ['xlsx', 'Khảo sát', '.shp-h.se'], ['pptx', 'Khảo sát', '.handle.h-se']]) {
    await open(join(out, 'smart.' + k)); const b0 = await at(sel).boundingBox(), c0 = await at('Trình duyệt').boundingBox();
    await page.mouse.click(b0.x + b0.width / 2, b0.y - 25); await page.waitForTimeout(150); if (!(await page.locator(H + hd).count())) { await page.mouse.click(b0.x + b0.width / 2, b0.y - 25); await page.waitForTimeout(150); }
    const h = await page.locator(H + hd).last().boundingBox(); await page.mouse.move(h.x + 3, h.y + 3); await page.mouse.down(); await page.mouse.move(h.x - 77, h.y - 37, { steps: 5 }); await page.mouse.up(); await page.waitForTimeout(200);
    const c1 = await at('Trình duyệt').boundingBox(); expect.ok(c1.x < c0.x - 30, k + ': hình co theo khung'); await page.screenshot({ path: join(out, `smart-co-${k}.png`) });
    const z = await save('smart-co.' + k), x = await z.file(KIND[k][1]).async('string'); expect.ok(/<(p:grpSp|wpg:wgp|xdr:grpSp)\b/.test(x) && !/relIds/.test(x), k + ' thành nhóm hình'); if (k === 'docx') expect.ok(/<wp:inline\b/.test(x), 'vẫn nằm cùng dòng chữ'); for (const n of NAMES) expect.equal(x.split(n).length, 2, k + ' chữ ' + n);
    await open(join(out, 'smart-co.' + k)); const c2 = await at('Trình duyệt').boundingBox(); expect.ok(Math.abs(c2.x - c1.x) < 6 && Math.abs(c2.y - c1.y) < 6, k + ` mở lại đúng chỗ ${c1.x},${c1.y} → ${c2.x},${c2.y}`);
  }
};
