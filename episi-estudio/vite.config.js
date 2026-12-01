import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
  define: {
    'window.__EPISI_SUPABASE_URL__': JSON.stringify(process.env.VITE_SUPABASE_URL || ''),
    'window.__EPISI_SUPABASE_ANON_KEY__': JSON.stringify(process.env.VITE_SUPABASE_ANON_KEY || '')
  }
});