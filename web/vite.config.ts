import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { viteSingleFile } from 'vite-plugin-singlefile';

const isSidecarBuild = process.env.BUILD_TARGET === 'sidecar';

export default defineConfig({
  base: '/',
  plugins: isSidecarBuild
    ? [
        react(),
        {
          name: 'inject-sidecar-preload',
          transformIndexHtml(html) {
            return html
              .replace('<head>', '<head>\n    <script src="/preload.js"></script>')
              .replace(/\s+crossorigin/g, '')
              .replace('<script type="module" src="/wv-app.js"></script>', '<script defer src="/wv-app.js"></script>');
          },
        },
      ]
    : [react(), viteSingleFile()],
  build: isSidecarBuild
    ? {
        target: 'es2022',
        outDir: 'dist-sidecar',
        emptyOutDir: true,
        cssCodeSplit: false,
        modulePreload: false,
        rollupOptions: {
          output: {
            format: 'iife',
            inlineDynamicImports: true,
            entryFileNames: 'wv-app.js',
            assetFileNames: (assetInfo) => {
              if (assetInfo.name && assetInfo.name.endsWith('.css')) {
                return 'wv-app.css';
              }
              return 'assets/[name][extname]';
            },
          },
        },
      }
    : {
        target: 'es2022',
        outDir: 'dist',
        emptyOutDir: true,
        assetsInlineLimit: 100_000_000,
        cssCodeSplit: false,
        rollupOptions: {
          output: {
            inlineDynamicImports: true,
          },
        },
      },
});
