import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { readFileSync } from 'node:fs';

const pkg = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8')) as { version: string };

export default defineConfig({
  plugins: [react()],
  base: './',
  define: { __APP_VERSION__: JSON.stringify(pkg.version) },
  // Tauri: giữ cổng cố định khi chạy `npm run tauri dev`, không xóa màn hình để thấy lỗi Rust
  server: { port: 5173, strictPort: true },
  clearScreen: false,
});
