import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';
export default defineConfig({ root: 'examples/embedded', plugins: [react()], server: { port: 5198, host: '127.0.0.1' }, build: { outDir: '../../node_modules/.cache/embedded', emptyOutDir: true } });
