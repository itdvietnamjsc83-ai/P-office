import { createRoot } from 'react-dom/client';
import App from './App';
import { runPrintWindow } from './shell/desktop';
import { applySpellPref } from './shell/spellpref';
import './styles.css';

// Bản cài đặt: cửa sổ in riêng (#__print:<mã>[;view]) chỉ hiển thị tài liệu in rồi gọi hộp thoại in
const pr = /^#__print:(.+)$/.exec(location.hash);
if (pr) void runPrintWindow(pr[1]);
else { applySpellPref(); createRoot(document.getElementById('root')!).render(<App />); }
