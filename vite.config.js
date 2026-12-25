import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

// Relative asset paths allow the same build to work at a GitHub Pages
// project URL (/<repository>/) as well as on a local preview server.
export default defineConfig({
  plugins: [react()],
  base: './'
});
