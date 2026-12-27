import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import tailwindcss from '@tailwindcss/vite';
import { VitePWA } from 'vite-plugin-pwa';
import path from 'node:path';

export default defineConfig({
  plugins: [
    react(),
    tailwindcss(),
    VitePWA({
      registerType: 'autoUpdate',
      injectRegister: 'auto',
      includeAssets: ['icons/icon.svg'],
      manifest: {
        id: '/',
        name: 'Huimao Docs',
        short_name: 'Huimao Docs',
        description:
          '100% 本地离线开源 Web Office（Word / Excel / PowerPoint / PDF）— Microsoft Office 体验 × Material 3 Expressive',
        start_url: '/',
        scope: '/',
        display: 'standalone',
        display_override: ['window-controls-overlay', 'tabbed', 'standalone'],
        background_color: '#F7F8FC',
        theme_color: '#3559B8',
        launch_handler: {
          client_mode: ['focus-existing', 'auto'],
        },
        icons: [
          {
            src: '/icons/icon.svg',
            sizes: 'any',
            type: 'image/svg+xml',
            purpose: 'any maskable',
          },
        ],
        file_handlers: [
          {
            action: '/?source=file-handler&type=word',
            accept: {
              'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'],
              'application/msword': ['.doc'],
              'application/vnd.oasis.opendocument.text': ['.odt'],
            },
          },
          {
            action: '/?source=file-handler&type=excel',
            accept: {
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
              'application/vnd.ms-excel': ['.xls'],
              'text/csv': ['.csv'],
              'application/vnd.oasis.opendocument.spreadsheet': ['.ods'],
            },
          },
          {
            action: '/?source=file-handler&type=ppt',
            accept: {
              'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'],
              'application/vnd.ms-powerpoint': ['.ppt'],
              'application/vnd.oasis.opendocument.presentation': ['.odp'],
            },
          },
          {
            action: '/?source=file-handler&type=pdf',
            accept: {
              'application/pdf': ['.pdf'],
            },
          },
        ],
      } as Record<string, unknown>,
      workbox: {
        globPatterns: ['**/*.{js,css,html,svg,png,woff2}'],
        maximumFileSizeToCacheInBytes: 30 * 1024 * 1024,
        runtimeCaching: [
          {
            urlPattern: /\/vendor\/(onlyoffice|x2t|fonts)\/.*/i,
            handler: 'CacheFirst',
            options: {
              cacheName: 'local-office-runtime-assets-v1',
              expiration: {
                maxEntries: 600,
                maxAgeSeconds: 60 * 60 * 24 * 365,
              },
              cacheableResponse: {
                statuses: [0, 200],
              },
            },
          },
        ],
      },
    }),
  ],
  resolve: {
    alias: {
      '@': path.resolve(__dirname, 'src'),
    },
  },
  worker: {
    format: 'iife',
  },
  server: {
    port: 5173,
    headers: {
      'Cache-Control': 'no-cache',
    },
  },
});
