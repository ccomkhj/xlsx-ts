import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';
import { api } from './server';
export default defineConfig({ root: 'examples/database', plugins: [react(), { name: 'api', configureServer: (s) => { s.middlewares.use(api); } }], server: { port: 5197, host: '127.0.0.1', watch: { ignored: ['**/data/**'] } } });
