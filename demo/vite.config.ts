import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// 支持 GitHub Pages 子路径部署（如 VITE_PAGES_BASE=/tilo-export/），本地默认相对路径。
export default defineConfig({
  base: process.env.VITE_PAGES_BASE || './',
  plugins: [react()],
});
