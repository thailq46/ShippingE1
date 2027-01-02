import react from '@vitejs/plugin-react';
import {defineConfig} from 'vite';

/**
 * Zero-dependency Vite plugin that inlines CSS, JS, fonts, and Web Workers
 * into a single self-contained `index.html` (ideal for Google Apps Script
 * HtmlService or offline single-file deployment without installing extra npm packages).
 */
function inlineSingleFilePlugin() {
  return {
    name: 'deliveryhub-inline-singlefile',
    apply: 'build',
    enforce: 'post',
    generateBundle(_options, bundle) {
      const htmlEntry = Object.values(bundle).find(
        (item) => item.type === 'asset' && item.fileName.endsWith('.html'),
      );
      if (!htmlEntry) return;

      const jsChunks = Object.values(bundle).filter(
        (item) => item.type === 'chunk' && item.fileName.endsWith('.js'),
      );
      const entryChunk = jsChunks.find((c) => c.isEntry) || jsChunks[0];
      const cssAssets = Object.values(bundle).filter(
        (item) => item.type === 'asset' && item.fileName.endsWith('.css'),
      );
      const workerAssets = Object.values(bundle).filter(
        (item) =>
          (item.type === 'asset' || item.type === 'chunk') &&
          item !== entryChunk &&
          item.fileName.endsWith('.js'),
      );

      let html = String(htmlEntry.source);

      // 1. Inline Web Workers into the main JS chunk as Blob URLs
      let entryCode = entryChunk ? entryChunk.code : '';
      for (const worker of workerAssets) {
        const wCode =
          worker.type === 'chunk' ? worker.code : String(worker.source);
        const baseName = worker.fileName.split('/').pop();
        const escapedFull = worker.fileName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const escapedBase = baseName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const nameAlt =
          escapedBase !== escapedFull
            ? `(?:\\./)?(?:${escapedFull}|${escapedBase})`
            : `(?:\\./)?${escapedFull}`;
        const blobExpr = `URL.createObjectURL(new Blob([${JSON.stringify(wCode)}],{type:"text/javascript"}))`;
        // Match nested Vite pattern inside new Worker(..., {type:"module"}): inline IIFE worker as classic Blob URL
        const nestedRe = new RegExp(
          `new URL\\(""+new URL\\("${nameAlt}",import\\.meta\\.url\\)\\.href,import\\.meta\\.url\\)(?:\\s*,\\s*\\{\\s*type\\s*:\\s*["']module["']\\s*\\})?`,
          'g',
        );
        entryCode = entryCode.replace(nestedRe, () => blobExpr);
        // Match direct Vite pattern: new URL("assets/xxx.js",import.meta.url)
        const directRe = new RegExp(
          `new URL\\("${nameAlt}",import\\.meta\\.url\\)(?:\\s*,\\s*\\{\\s*type\\s*:\\s*["']module["']\\s*\\})?`,
          'g',
        );
        entryCode = entryCode.replace(directRe, () => blobExpr);
      }

      // 2. Replace any external <link rel="stylesheet" href="..."> with inline <style>
      let combinedCss = '';
      for (const css of cssAssets) {
        combinedCss += `\n${String(css.source)}`;
      }
      html = html.replace(
        /<link\b[^>]*rel=["']stylesheet["'][^>]*>/gi,
        () => '',
      );
      if (combinedCss.trim()) {
        const safeCss = combinedCss.replace(/<\/style/gi, '<\\/style');
        html = html.replace(
          /<\/head>/i,
          () => `<style>${safeCss}</style>\n</head>`,
        );
      }

      // 3. Remove any modulepreload links pointing to bundled chunks
      html = html.replace(/<link\b[^>]*rel=["']modulepreload["'][^>]*>/gi, () => '');

      // 4. Inline the main JS bundle (replace external <script type="module" src="...">)
      const safeJs = entryCode.replace(/<\/script/gi, '<\\/script');
      let scriptInlined = false;
      html = html.replace(
        /<script\b[^>]*type=["']module["'][^>]*src=["'][^"']+["'][^>]*><\/script>/gi,
        () => {
          scriptInlined = true;
          return '';
        },
      );
      if (scriptInlined) {
        html = html.replace(
          /<\/body>/i,
          () => `<script type="module">${safeJs}</script>\n</body>`,
        );
      }

      // 5. Remove every extra bundle entry so dist-single/ contains ONLY index.html
      htmlEntry.source = html;
      for (const key of Object.keys(bundle)) {
        if (bundle[key] !== htmlEntry) {
          delete bundle[key];
        }
      }
    },
  };
}

export default defineConfig(({mode}) => {
  const isSingle = mode === 'singlefile';

  if (isSingle) {
    return {
      base: './',
      plugins: [react(), inlineSingleFilePlugin()],
      worker: {
        format: 'iife',
        rollupOptions: {
          output: {
            inlineDynamicImports: true,
          },
        },
      },
      build: {
        outDir: 'dist-single',
        emptyOutDir: true,
        copyPublicDir: false,
        cssCodeSplit: false,
        assetsInlineLimit: 100000000,
        modulePreload: false,
        rollupOptions: {
          output: {
            inlineDynamicImports: true,
          },
        },
      },
    };
  }

  return {
    base: './',
    plugins: [react()],
    server: {
      port: 5173,
      open: false,
    },
    build: {
      rollupOptions: {
        output: {
          manualChunks: {
            xlsx: ['xlsx'],
            exceljs: ['exceljs'],
          },
        },
      },
    },
  };
});
