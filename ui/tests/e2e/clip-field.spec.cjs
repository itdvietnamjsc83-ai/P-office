/* 26/12/2026 – Cắt/Sao chép/Dán của thanh lệnh theo đúng chỗ con trỏ: ô Sheet đang sửa, thanh công thức, ghi chú trang chiếu, đầu trang và
   hộp văn bản của Writer (trước đây lấy cả ô, cắt mất trang chiếu, chép cả hộp văn bản). Ctrl+X/C/V trong hộp văn bản cũng vậy. */
const { clipContext } = require('./lib/mac-clip.cjs');

module.exports = async ({ browser, baseURL, expect, step, mac }) => {
  const ctx = await clipContext(browser, baseURL, mac);
  let p;
  const open = async (h, sel) => { if (p) await p.close(); p = await ctx.newPage(); await p.goto(baseURL + h); await p.waitForSelector(sel); await p.waitForTimeout(500); };
  const cmd = async (t) => { await p.locator(`.ribbon button[title^="${t}"]`).first().click(); await p.waitForTimeout(350); };
  const back = async (n) => { for (let i = 0; i < n; i++) await p.keyboard.press('Shift+ArrowLeft'); };
  const tab = (t) => p.locator('.rtabs button, .tabs button, [role=tab]').filter({ hasText: new RegExp('^' + t + '$') }).first().click();
  const val = () => p.evaluate(() => document.activeElement.value);

  step('Sheet: ô đang sửa');
  await open('#sheet', 'td[data-a="A1"]'); 
  await p.evaluate(() => { window.__l = []; for (const t of ['mousedown', 'focusin', 'focusout', 'mouseup', 'click', 'keydown', 'input', 'select']) window.addEventListener(t, (e) => { const n = document.querySelector('.namebox'); window.__l.push([t, e.key ?? '', e.target.className?.slice?.(0, 12), document.activeElement?.className?.slice?.(0, 12), n.value, n.selectionStart, n.selectionEnd].join(',')); }); });
  await p.click('.namebox'); await p.keyboard.type('H30'); await p.keyboard.press('Enter'); await p.waitForTimeout(200);
  expect.equal(await p.locator('.namebox').inputValue(), 'H30', await p.evaluate(() => window.__l.join(' | ')));
 
  await p.keyboard.type('mot hai ba'); await p.keyboard.press('F2'); await back(3);
  await cmd('Cắt'); expect.equal(await val(), 'mot hai'); await cmd('Dán'); expect.equal(await val(), 'mot hai ba');
  await p.keyboard.press('Enter'); expect.equal(await p.locator('td[data-a="H30"]').innerText(), 'mot hai ba');
  step('Sheet: thanh công thức; không sửa ô thì vẫn chép cả ô');
  await p.keyboard.press('ArrowUp'); await p.locator('.formula-bar textarea, .formula-bar input:not(.namebox)').first().click(); await p.keyboard.press('End'); await back(3);
  await cmd('Sao chép'); await p.keyboard.press('End'); await cmd('Dán'); expect.equal(await val(), 'mot hai ba ba'); await p.keyboard.press('Enter');
  await p.locator('td[data-a="H30"]').click(); await cmd('Sao chép'); await p.locator('td[data-a="H33"]').click(); await cmd('Dán'); expect.equal(await p.locator('td[data-a="H33"]').innerText(), 'mot hai ba ba');

  step('Slide: ghi chú');
  await open('#slide', '.slide-stage .sl-ph'); if (!await p.locator('textarea.notes').count()) await p.locator('.notes-split').click();
  const n = () => p.locator('.thumbs .thumb').count(), n0 = await n();
  await p.locator('textarea.notes').fill('mot hai ba'); await p.keyboard.press('End'); await back(3);
  await cmd('Cắt'); expect.equal(await n(), n0, 'còn đủ trang chiếu'); expect.equal(await val(), 'mot hai'); await cmd('Dán'); expect.equal(await val(), 'mot hai ba'); expect.equal(await n(), n0);

  step('Writer: đầu trang');
  await open('#writer', '.body-ed p'); await p.dblclick('.sheet-ov >> nth=0 >> .hf.hdr'); await p.waitForSelector('.hf.hdr.hf-mode'); await p.click('.sheet-ov >> nth=0 >> .hf.hdr .slot.s1');
  await p.keyboard.type('mot hai ba'); await back(3); await tab('Trang đầu');
  const hf = () => p.evaluate(() => document.activeElement.innerText.trim());
  await cmd('Cắt'); expect.equal(await hf(), 'mot hai'); await cmd('Dán'); expect.equal(await hf(), 'mot hai ba');

  const box = async () => { await open('#writer', '.body-ed p'); await tab('Chèn'); await p.click('button:has-text("Hộp văn bản")'); await p.waitForTimeout(600); await p.keyboard.type('mot hai ba'); await tab('Trang đầu'); };
  const tx = () => p.evaluate(() => { const l = [...document.querySelectorAll('.body-ed .wsh-tx')]; return { n: l.length, t: [...l[0].querySelectorAll('[data-b]')].map((x) => x.textContent.replace(/[\u200b\u00a0]/g, (c) => (c === '\u200b' ? '' : ' '))) }; });
  const body = () => p.evaluate(() => [...document.querySelectorAll('.body-ed p')].map((x) => { const c = x.cloneNode(true); c.querySelectorAll('.wsh').forEach((e) => e.remove()); return c.textContent.replace(/\u200b/g, ''); }));
  for (const how of ['thanh lệnh', 'phím tắt']) {
    const cut = () => (how === 'phím tắt' ? p.keyboard.press('ControlOrMeta+x').then(() => p.waitForTimeout(300)) : cmd('Cắt')), paste = () => (how === 'phím tắt' ? p.keyboard.press('ControlOrMeta+v').then(() => p.waitForTimeout(300)) : cmd('Dán'));
    step('Writer: hộp văn bản, ' + how); await box(); const b0 = await body();
    await back(3); await cut(); expect.deepEqual(await tx(), { n: 1, t: ['mot hai'] }); await paste(); expect.deepEqual(await tx(), { n: 1, t: ['mot hai ba'] }, 'chỉ dán chữ, không sinh hộp mới');
    await p.keyboard.press('Enter'); await p.keyboard.type('bon'); await p.keyboard.press('Shift+ArrowUp'); await p.keyboard.press('Shift+Home');
    await cut(); await paste(); expect.deepEqual(await tx(), { n: 1, t: ['mot hai ba', 'bon'] }, 'cắt dán hai đoạn trong hộp'); expect.deepEqual(await body(), b0, 'thân bài không đổi');
  }
  step('Writer: chép hai đoạn thân bài, dán vào giữa chữ trong hộp; hoàn tác');
  await box(); const b1 = await body();
  const two = await p.evaluate(() => { const l = [...document.querySelectorAll('.body-ed > p')].filter((x) => x.textContent.length > 20 && !x.querySelector('.wsh')).slice(0, 1).map((x) => [x, x.nextElementSibling])[0]; const f = (e) => document.createTreeWalker(e, 4).nextNode(); const r = document.createRange(); r.setStart(f(l[0]), 0); const e = f(l[1]); r.setEnd(e, Math.min(5, e.length)); document.querySelector('.body-ed').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r); return [l[0].textContent, e.data.slice(0, 5)]; });
  await cmd('Sao chép');
  await p.evaluate(() => { const x = document.querySelector('.body-ed .wsh-tx'), t = document.createTreeWalker(x, 4).nextNode(); x.focus(); const s = getSelection(), r = document.createRange(); r.setStart(t, 3); r.collapse(true); s.removeAllRanges(); s.addRange(r); });
  await cmd('Dán'); let t = await tx(); expect.equal(t.n, 1); expect.deepEqual(t.t, ['mot' + two[0].replace(/\u00a0/g, ' '), two[1] + ' hai ba']); expect.deepEqual(await body(), b1);
  await p.keyboard.press('ControlOrMeta+z'); await p.waitForTimeout(300); expect.deepEqual((await tx()).t, ['mot hai ba']);
  step('Writer: chép hai đoạn trong hộp, dán ra thân bài');
  await box(); await p.keyboard.press('Enter'); await p.keyboard.type('bon'); await p.keyboard.press('ControlOrMeta+a'); await p.keyboard.press('ControlOrMeta+c'); await p.waitForTimeout(200);
  await p.evaluate(() => { const l = [...document.querySelectorAll('.body-ed > p')].filter((x) => x.textContent.length > 20 && !x.querySelector('.wsh'))[0]; const r = document.createRange(); r.selectNodeContents(l); r.collapse(false); document.querySelector('.body-ed').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r); });
  await p.keyboard.press('ControlOrMeta+v'); await p.waitForTimeout(400); t = await tx(); expect.deepEqual(t, { n: 1, t: ['mot hai ba', 'bon'] }, 'hộp giữ nguyên, không có hộp mới');
  const b2 = await body(); expect.ok(b2.some((x) => x.endsWith('mot hai ba')) && b2.some((x) => x.startsWith('bon')), 'hai đoạn ở thân bài'); expect.equal(await p.locator('.body-ed > p > [data-b], .body-ed > [data-b]').count(), 0, 'thân bài không còn thẻ của hộp');
  await ctx.close();
};
