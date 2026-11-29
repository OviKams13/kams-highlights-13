import { fileURLToPath, URL } from 'node:url';
import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import { VitePWA } from 'vite-plugin-pwa';
import { configDefaults, defineConfig } from 'vitest/config';
import { SHARE_ACTION, SHARE_FIELD } from './src/pwa/share.ts';

const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export default defineConfig({
  plugins: [
    react(),
    tailwindcss(),
    // Installable and offline (phase 9). The service worker is src/pwa/sw.ts.
    VitePWA({
      strategies: 'injectManifest', // our own worker: it receives shared files
      srcDir: 'src/pwa',
      filename: 'sw.ts',
      registerType: 'prompt', // a new version waits for the user
      injectRegister: false, // src/app/UpdatePrompt.tsx registers it
      // The app shell; the plugin adds the manifest. The icons are already matched
      // here, so they are not listed a second time.
      includeManifestIcons: false,
      injectManifest: { globPatterns: ['**/*.{js,css,html,svg,png}'] },
      manifest: {
        id: '/',
        name: 'Kams Highlights 13',
        short_name: 'KH13',
        description: 'Highlight words in a .docx, on your device.',
        lang: 'en',
        start_url: '/',
        scope: '/',
        display: 'standalone',
        theme_color: '#f3f3f1', // as in index.html
        background_color: '#f3f3f1',
        icons: [
          { src: '/icons/icon-192.png', sizes: '192x192', type: 'image/png' },
          { src: '/icons/icon-512.png', sizes: '512x512', type: 'image/png' },
          {
            src: '/icons/icon-maskable-512.png',
            sizes: '512x512',
            type: 'image/png',
            purpose: 'maskable',
          },
        ],
        // "Open with" on desktop Chrome and Edge.
        file_handlers: [{ action: '/', accept: { [DOCX_TYPE]: ['.docx'] } }],
        // Share to the app on Android.
        share_target: {
          action: SHARE_ACTION,
          method: 'POST',
          enctype: 'multipart/form-data',
          params: { files: [{ name: SHARE_FIELD, accept: [DOCX_TYPE, '.docx'] }] },
        },
      },
    }),
  ],
  resolve: {
    alias: { '@': fileURLToPath(new URL('./src', import.meta.url)) },
  },
  test: {
    // Builds the synthetic .docx fixtures once, before any test file runs.
    globalSetup: ['./tests/global-setup.ts'],
    // The plugin's virtual module cannot be loaded by the test runner.
    alias: {
      'virtual:pwa-register/react': fileURLToPath(
        new URL('./src/pwa/testing-register.ts', import.meta.url),
      ),
    },
    projects: [
      {
        // Default: plain Node (src/core, src/storage, src/pwa, tests/).
        extends: true,
        test: {
          name: 'node',
          environment: 'node',
          include: ['src/**/*.test.{ts,tsx}', 'tests/**/*.test.ts'],
          exclude: [...configDefaults.exclude, 'src/docx/**', 'src/ui/**', 'src/app/**'],
        },
      },
      {
        // Browser code runs in a simulated browser: React (src/ui, src/app) and the
        // .docx reader, which uses the browser DOMParser (src/docx).
        extends: true,
        test: {
          name: 'dom',
          environment: 'jsdom',
          include: [
            'src/docx/**/*.test.ts',
            'src/ui/**/*.test.{ts,tsx}',
            'src/app/**/*.test.{ts,tsx}',
          ],
        },
      },
    ],
  },
});
