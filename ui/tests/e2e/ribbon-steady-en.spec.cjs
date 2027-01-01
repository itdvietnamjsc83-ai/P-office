/* 29/12/2026 – nguyên tắc C14 (nút trên Ribbon đủ chữ, không đè nhau, đứng yên) áp dụng cả cho giao diện tiếng Anh: chạy lại ribbon-steady với tiếng Anh */
module.exports = async (o) => { await o.page.addInitScript(() => { try { localStorage.setItem('poffice.lang', 'en'); } catch { /* trang trắng không có chỗ lưu */ } }); await require('./ribbon-steady.spec.cjs')(o); };
