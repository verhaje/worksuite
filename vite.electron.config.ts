import { defineConfig } from 'vite';
import { resolve } from 'path';

/**
 * Builds the Electron main process and preload script as CommonJS bundles.
 * CJS is required because Electron's main process runs in Node.js, and the
 * root package.json uses "type": "module".
 */
export default defineConfig({
  build: {
    rollupOptions: {
      input: {
        main: resolve(__dirname, 'electron/main.ts'),
        preload: resolve(__dirname, 'electron/preload.ts'),
      },
      output: {
        format: 'cjs',
        // Use .cjs extension so Node.js treats them as CommonJS even though
        // the root package is "type": "module".
        entryFileNames: '[name].cjs',
        chunkFileNames: '[name].cjs',
      },
      external: [
        'electron',
        'path',
        'fs',
        'url',
        'os',
        'child_process',
        'crypto',
        'util',
        'stream',
        'events',
        'buffer',
        'net',
        'http',
        'https',
        '@microsoft/windows-ai-electron',
      ],
    },
    outDir: 'electron/dist',
    emptyOutDir: true,
    minify: false,
    sourcemap: true,
    // Do not copy public assets — this build is not for the web renderer.
    copyPublicDir: false,
  },
});
