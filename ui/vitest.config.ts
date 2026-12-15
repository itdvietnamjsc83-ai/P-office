import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    // LibreOffice (soffice) dùng chung hồ sơ người dùng → không chạy song song các tệp kiểm thử
    fileParallelism: false,
    environment: 'jsdom',
    include: ['tests/unit/**/*.test.ts'],
    testTimeout: 30000,
  },
});
