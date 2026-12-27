import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { readFileSync } from 'node:fs';
import { PROTECT, protect } from './protect';

const pkg = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8')) as { version: string };

export default defineConfig({
  plugins: [react(), ...(PROTECT ? [protect(pkg.version)] : [])],
  ...(PROTECT ? { build: { sourcemap: false, rollupOptions: { output: { manualChunks: (id: string) => (id.includes('/node_modules/') ? 'vendor' : undefined) } } } } : {}),
  base: './',
  define: { __APP_VERSION__: JSON.stringify(pkg.version) },
  // Tauri: giữ cổng cố định khi chạy `npm run tauri dev`, không xóa màn hình để thấy lỗi Rust
  server: { port: 5173, strictPort: true },
  clearScreen: false,
});
