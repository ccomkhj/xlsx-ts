import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';
export default defineConfig({ root: 'examples/playground', plugins: [react()], server: { port: 5199, host: '127.0.0.1' }, build: { outDir: '../../node_modules/.cache/playground', emptyOutDir: true } });
