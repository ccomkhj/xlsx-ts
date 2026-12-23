import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';
export default defineConfig({ root: 'examples/charts-gallery', plugins: [react()], build: { outDir: '../../node_modules/.cache/charts-gallery', emptyOutDir: true } });
