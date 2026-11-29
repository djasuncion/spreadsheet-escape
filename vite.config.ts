import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  plugins: [react(), tailwindcss()],
  server: { port: 4109, strictPort: true },
  preview: { port: 4209, strictPort: true },
  test: {
    include: ['tests/**/*.test.ts'],
    coverage: {
      provider: 'v8',
      include: ['src/rules/**', 'src/compare/**', 'src/score/**'],
      thresholds: {
        'src/rules/**': { lines: 90 },
        'src/compare/**': { lines: 90 },
        'src/score/**': { lines: 90 },
      },
    },
  },
});
