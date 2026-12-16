import { defineConfig } from 'vite';
import { VitePWA } from 'vite-plugin-pwa';

export default defineConfig({
  build: { chunkSizeWarningLimit: 1500 },
  // build/nén dist.zip không được làm sập server dev
  server: { watch: { ignored: ['**/dist/**', '**/dist.zip', '**/supabase/**'] } },
  plugins: [
    VitePWA({
      registerType: 'prompt', // có bản mới thì hiện hộp thoại bắt buộc "Cập nhật ngay" (không có nút bỏ qua)
      includeAssets: ['icons/icon-192.png', 'icons/icon-512.png'],
      manifest: {
        name: 'Theo dõi thao tác chuẩn CN',
        short_name: 'Thao tác chuẩn',
        lang: 'vi',
        start_url: '/',
        scope: '/',
        display: 'standalone',
        background_color: '#f5f6f8',
        theme_color: '#1f5fd1',
        icons: [
          { src: 'icons/icon-192.png', sizes: '192x192', type: 'image/png' },
          { src: 'icons/icon-512.png', sizes: '512x512', type: 'image/png' },
          { src: 'icons/icon-512-maskable.png', sizes: '512x512', type: 'image/png', purpose: 'maskable' },
        ],
      },
      workbox: {
        globPatterns: ['**/*.{js,css,html,png,svg,woff2}'],
        maximumFileSizeToCacheInBytes: 5 * 1024 * 1024, // ExcelJS khá nặng
        navigateFallback: '/index.html',
        // API Supabase không cache ở SW: dữ liệu offline do IndexedDB (store.js) đảm nhiệm
        runtimeCaching: [],
      },
    }),
  ],
});
