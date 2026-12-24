import { defineConfig } from 'vite';

export default defineConfig({
  server: {
    // Autoriza solo el dominio temporal actual de Cloudflare para esta demostración.
    allowedHosts: ['files-advisory-apps-half.trycloudflare.com'],
  },
});
