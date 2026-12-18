import { createRoot } from 'react-dom/client';
import App from './App';
import { applyUiScale, runPrintWindow } from './shell/desktop';
import { installMacHomeEnd } from './shell/mac-keys';
import { installHairline } from './shell/hairline';
import { applySpellPref } from './shell/spellpref';
import './styles.css';

// Bản cài đặt: cửa sổ in riêng (#__print:<mã>[;view]) chỉ hiển thị tài liệu in rồi gọi hộp thoại in
const pr = /^#__print:(.+)$/.exec(location.hash);
if (pr) void runPrintWindow(pr[1]);
else { applySpellPref(); applyUiScale(); installHairline(); installMacHomeEnd(); window.addEventListener('storage', (e) => { if (e.key === 'poffice.uiScale') applyUiScale(); }); createRoot(document.getElementById('root')!).render(<App />); }
