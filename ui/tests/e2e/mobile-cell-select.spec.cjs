/* 23/12/2026 – chọn ô bảng trên màn cảm ứng: chạm đúp chọn từ trong ô, kéo tay cầm cuối sang ô khác rồi thả → chọn TRỌN
   các ô trong hình chữ nhật (td.tsel) như kéo chuột trên máy tính (writer-cell-select); kéo trong cùng một ô thì chỉ bôi đen chữ.
   formfactor installTouchSelect phát po-touch-select khi thả tay cầm; Writer gọi cellPair/cellRect/markCells. */
module.exports = async ({ browser, baseURL, expect, step }) => {
  const ctx = await browser.newContext({ viewport: { width: 884, height: 1030 }, hasTouch: true });
  const page = await ctx.newPage();
  await page.goto(baseURL + '?ff=tablet#writer');
  await page.waitForSelector('.t-row');
  await page.locator('.body-ed p').first().click();
  await page.keyboard.press('Control+End'); await page.keyboard.press('Enter');
  // bảng 3×3, ô (r,c) = "oRC"; chèn thẳng vào tài liệu rồi báo input để chia trang lại
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    const t = document.createElement('table'); t.id = 'zt';
    t.innerHTML = '<tbody>' + [1, 2, 3].map((r) => '<tr>' + [1, 2, 3].map((c) => `<td style="border:1px solid #000;padding:4px 8px"><p>o${r}${c}</p></td>`).join('') + '</tr>').join('') + '</tbody>';
    const sel = getSelection(); const p = sel.anchorNode && (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement).closest('p');
    (p && p.parentElement === ed ? p : ed.lastElementChild).after(t);
    ed.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
  });
  await page.waitForTimeout(500);
  const st = () => page.evaluate(() => [...document.querySelectorAll('#zt td')].map((c) => (c.classList.contains('tsel') ? 1 : 0)).join(''));
  /** điểm giữa chữ của ô (r,c) */
  const txt = (r, c) => page.evaluate(([r, c]) => { const td = document.querySelectorAll('#zt tr')[r - 1].cells[c - 1]; const rg = document.createRange(); rg.selectNodeContents(td.querySelector('p').firstChild); const q = rg.getBoundingClientRect(); return { x: q.left + q.width / 2, y: q.top + q.height / 2, h: q.height }; }, [r, c]);
  const dblTap = async (pt) => { await page.touchscreen.tap(pt.x, pt.y); await page.waitForTimeout(60); await page.touchscreen.tap(pt.x, pt.y); await page.waitForTimeout(250); };
  /** kéo tay cầm cuối tới điểm chữ pt (ngón tay đặt dưới dòng chữ 14 px + nửa dòng, như formfactor tính) */
  const dragEnd = async (pt) => {
    const he = await page.locator('.sel-h-e i').boundingBox();
    await page.mouse.move(he.x + 11, he.y + 11); await page.mouse.down();
    await page.mouse.move(pt.x, pt.y + 14 + pt.h / 2, { steps: 8 }); await page.mouse.up();
    await page.waitForTimeout(150);
  };

  step('Chạm đúp ô 1,1 → bôi đen từ, có tay cầm; kéo tay cầm cuối sang ô 2,2 → chọn trọn 4 ô, không còn bôi đen chữ, tay cầm ẩn');
  await page.evaluate(() => document.getElementById('zt').scrollIntoView({ block: 'center' }));
  await dblTap(await txt(1, 1));
  expect.equal(await page.evaluate(() => getSelection().toString()), 'o11', 'chạm đúp chọn chữ trong ô');
  expect.ok(await page.locator('.sel-h-e i').isVisible(), 'có tay cầm cuối');
  await dragEnd(await txt(2, 2));
  expect.equal(await st(), '110110000', 'chọn trọn 4 ô');
  expect.ok(await page.evaluate(() => getSelection().isCollapsed), 'không còn vùng bôi đen chữ');
  expect.ok(!(await page.locator('.sel-h-e i').isVisible()), 'tay cầm ẩn khi đã chọn ô');

  step('Kéo tay cầm trong cùng một ô → chỉ bôi đen chữ, không chọn ô');
  await page.evaluate(() => { const td = document.querySelectorAll('#zt tr')[2].cells[0]; td.querySelector('p').textContent = 'một hai ba'; });
  await dblTap(await txt(3, 1));
  const w2 = await page.evaluate(() => { const p = document.querySelectorAll('#zt tr')[2].cells[0].querySelector('p'); const rg = document.createRange(); rg.setStart(p.firstChild, 8); rg.setEnd(p.firstChild, 10); const q = rg.getBoundingClientRect(); return { x: q.right - 1, y: q.top + q.height / 2, h: q.height }; });
  await dragEnd(w2);
  expect.equal(await st(), '000000000', 'không ô nào được chọn');
  expect.ok(!(await page.evaluate(() => getSelection().isCollapsed)), 'vẫn còn vùng bôi đen chữ');
  await ctx.close();
};
