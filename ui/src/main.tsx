import { fixRecentNames } from './shell/recent';
import { createRoot } from 'react-dom/client';
import App from './App';
import { AudienceShow } from './apps/slide/SlideShow';
import { applyUiScale, runPrintWindow } from './shell/desktop';
import { installMacHomeEnd } from './shell/mac-keys';
import { installHairline } from './shell/hairline';
import { installSelectOnFocus } from './shell/select-on-focus';
import { startLicense } from './shell/license';
import { applySpellPref } from './shell/spellpref';
import { installCompatFonts } from './shell/compat-fonts';
import './styles.css';

fixRecentNames(); // Android: mục Gần đây lưu từ bản cũ mang mã số thay cho tên tệp
installCompatFonts(); // Android: phông cùng số đo với phông Windows – chia dòng/trang như Word

// Bản cài đặt: cửa sổ in riêng (#__print:<mã>[;view]) chỉ hiển thị tài liệu in rồi gọi hộp thoại in
const pr = /^#__print:(.+)$/.exec(location.hash);
const sh = /^#__show:([\w-]+)$/.exec(location.hash);
if (pr) void runPrintWindow(pr[1]);
// cửa sổ khán giả của trình chiếu hai màn hình
else if (sh) { document.title = 'P.Office – Trình chiếu'; createRoot(document.getElementById('root')!).render(<AudienceShow id={sh[1]} />); }
else { void startLicense(); applySpellPref(); applyUiScale(); installHairline(); installMacHomeEnd(); installSelectOnFocus(); window.addEventListener('storage', (e) => { if (e.key === 'poffice.uiScale') applyUiScale(); }); createRoot(document.getElementById('root')!).render(<App />); }
