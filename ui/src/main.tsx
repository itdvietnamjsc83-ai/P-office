import { fixRecentNames } from './shell/recent';
import { createRoot } from 'react-dom/client';
import App from './App';
import { AudienceShow } from './apps/slide/SlideShow';
import { applyUiScale, runPrintWindow, setupMacTitle } from './shell/desktop';
import { installMacHomeEnd } from './shell/mac-keys';
import { installHairline } from './shell/hairline';
import { installSelectOnFocus } from './shell/select-on-focus';
import { startLicense } from './shell/license';
import { applySpellPref } from './shell/spellpref';
import { installCompatFonts, installOfficeFonts } from './shell/compat-fonts';
import { setMenuLang } from './shell/desktop';
import { savedLang, startLang, t } from './i18n/core';
import './styles.css';

fixRecentNames(); // Android: mục Gần đây lưu từ bản cũ mang mã số thay cho tên tệp
installOfficeFonts(); // máy tính: phông Office mà máy thiếu (Aptos Narrow…) → phông cùng bề rộng chữ
installCompatFonts(); // Android: phông cùng số đo với phông Windows – chia dòng/trang như Word

// Bản cài đặt: cửa sổ in riêng (#__print:<mã>[;view]) chỉ hiển thị tài liệu in rồi gọi hộp thoại in
const pr = /^#__print:(.+)$/.exec(location.hash);
const sh = /^#__show:([\w-]+)$/.exec(location.hash);
// tiếng Anh: nạp từ điển xong mới dựng giao diện
const go = () => {
if (pr) void runPrintWindow(pr[1]);
// cửa sổ khán giả của trình chiếu hai màn hình
else if (sh) { document.title = t('P.Office – Trình chiếu'); createRoot(document.getElementById('root')!).render(<AudienceShow id={sh[1]} />); }
else { void startLicense(); applySpellPref(); applyUiScale(); setupMacTitle(); installHairline(); installMacHomeEnd(); installSelectOnFocus(); window.addEventListener('storage', (e) => { if (e.key === 'poffice.uiScale') applyUiScale(); }); createRoot(document.getElementById('root')!).render(<App />); }
};
if (savedLang() === 'en') void startLang().then(() => { go(); if (!pr && !sh) setMenuLang(true); }); else go();
