/* Vuốt bằng chạm thật (CDP) cho các kịch bản màn cảm ứng. */
const H = '.doc-host:not([hidden]) ';
exports.touch = async ({ cx, p, baseURL, expect, step, ff, who }) => {
  const cdp = await cx.newCDPSession(p);
  const swipe = async (x, y, dx, dy) => {
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x, y }] });
    for (let i = 1; i <= 8; i++) { await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x: x + dx * i / 8, y: y + dy * i / 8 }] }); await p.waitForTimeout(16); }
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] }); await p.waitForTimeout(700);
  };
  /** vuốt bắt đầu ngay trên phần tử q thứ n nằm trong khung cuộn box: khung phải cuộn, on() không đổi */
  const slides = async (name, box, q, on, axis = 'y') => {
    const c = await p.evaluate(([box, q, axis]) => {
      const b = document.querySelector(box); if (!b) return null; b.scrollTop = 0; b.scrollLeft = 0; const r = b.getBoundingClientRect();
      const v = { l: Math.max(0, r.left), t: Math.max(0, r.top), r: Math.min(innerWidth, r.right), b: Math.min(innerHeight, r.bottom) };
      const l = [...b.querySelectorAll(q)].map((e) => e.getBoundingClientRect()).filter((x) => x.width > 3 && x.height > 3).map((x) => ({ x: x.left + x.width / 2, y: x.top + x.height / 2 })).filter((x) => x.x > v.l + 4 && x.x < v.r - 4 && x.y > v.t + 4 && x.y < v.b - 4 && document.elementFromPoint(x.x, x.y)?.closest(q));
      const k = l.sort((a, z) => (axis === 'y' ? z.y - a.y : z.x - a.x))[0];
      return { k, room: axis === 'y' ? b.scrollHeight - b.clientHeight : b.scrollWidth - b.clientWidth };
    }, [box, q, axis]);
    expect.ok(c && c.k && c.room > 20, `${who} › ${name}: thiếu chỗ để thử ${JSON.stringify(c)}`);
    const a = on ? await p.evaluate(on) : 0; await p.waitForTimeout(100);
    await swipe(c.k.x, c.k.y, axis === 'x' ? -150 : 0, axis === 'y' ? -150 : 0);
    const z = await p.evaluate(([box, axis]) => { const b = document.querySelector(box); return b ? (axis === 'y' ? b.scrollTop : b.scrollLeft) : -1; }, [box, axis]);
    expect.ok(z >= Math.min(60, c.room - 2), `${who} › ${name}: vuốt trên nội dung không lướt (${z}/${c.room})`);
    if (on) expect.equal(await p.evaluate(on), a, `${who} › ${name}: vuốt không được chọn trang khác`);
    step(`${who} › ${name}: vuốt ngay trên nội dung thì lướt`);
  };
  const open = async (app, wait) => { await p.goto('about:blank'); await p.goto(`${baseURL}?ff=${ff}#${app}`); await p.waitForSelector(H + wait); await p.waitForTimeout(900); };
  const cmd = async (tab, name) => { // bấm lệnh trên Ribbon bằng mã: ở đây chỉ thử thao tác vuốt
    const q = ff === 'phone' ? H + '.m-bar button' : H + 'nav.tabs button.tab'; const t = p.locator(q).filter({ hasText: new RegExp('^\\s*' + tab + '\\s*$') }).first(); await t.evaluate((e) => e.click()); await p.waitForTimeout(300);
    let b = p.locator(H + '.rb-btn, .m-sheet .rb-btn').filter({ hasText: name }).first();
    if (!(await b.count())) { await p.locator('.t-more-btn:visible').first().click(); await p.waitForTimeout(300); }
    await b.evaluate((e) => e.click()); await p.waitForTimeout(500); if (await p.locator('.m-sheet').count()) { await p.keyboard.press('Escape'); await p.waitForTimeout(300); }
  };
  return { swipe, slides, open, cmd };
};
