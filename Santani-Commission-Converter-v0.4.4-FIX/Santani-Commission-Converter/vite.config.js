import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';

export default defineConfig({
  plugins: [react()],
  // GitHub Pages project site path. Change this if the repository name changes.
  base: process.env.GITHUB_PAGES === 'true' ? '/Santani-Commission-Converter/' : '/',
});
