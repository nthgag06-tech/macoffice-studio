import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import path from 'path';

export default defineConfig({
  plugins: [react()],
  base: './',
  resolve: {
    alias: {
      '@': path.resolve(__dirname, 'src'),
    },
  },
  define: {
    global: 'globalThis',
  },
  optimizeDeps: {
    include: ['jszip', 'exceljs', 'hyperformula', 'docx', 'docx-preview', 'pptxgenjs'],
  },
  build: {
    outDir: 'dist',
    emptyOutDir: true,
    target: 'es2022',
    chunkSizeWarningLimit: 2000,
    rollupOptions: {
      output: {
        manualChunks: {
          'office-word': ['@tiptap/react', '@tiptap/starter-kit', 'docx', 'docx-preview'],
          'office-excel': ['exceljs', 'hyperformula'],
          'office-ppt': ['pptxgenjs', 'jszip'],
        },
      },
    },
  },
  server: {
    port: 5173,
    strictPort: true,
  },
});
