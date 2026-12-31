// Tệp mẫu của sổ kịch bản vận hành thử người dùng gửi 31/12/2026 (Kich_ban_van_hanh_thu_POffice.xlsx): không để trong kho mã, chép từ thư mục chung sang /tmp/kb/m
const fs = require('node:fs');
const SRC = process.env.KB_MAU || '/mnt/project-files/poffice/kiem-thu/mau-kich-ban';
const TO = '/tmp/kb/m'; fs.mkdirSync(TO, { recursive: true });
const NAME = { bang: 'Bảng.docx', dai: 'Dai.docx', dutoan: 'Dutoan.xlsx', lon: 'Lon.xlsx', hop: 'Hop.pptx' };
/** bản sao mới cho mỗi lần dùng (Bat_dau: mỗi ca một bản sao mới của tệp mẫu) */
let n = 0;
module.exports = (k) => { const s = `${SRC}/${NAME[k] ?? k}`; if (!fs.existsSync(s)) throw new Error('Thiếu tệp mẫu: ' + s); const d = `${TO}/${k}-${process.pid}-${n++}${s.slice(s.lastIndexOf('.'))}`; fs.copyFileSync(s, d); return d; };
