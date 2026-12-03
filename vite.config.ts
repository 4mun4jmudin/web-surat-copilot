import { defineConfig } from 'vite';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));

export default defineConfig({
  build: {
    lib: {
      entry: path.resolve(__dirname, 'src/editor/index.ts'),
      formats: ['es'],
      fileName: () => 'unifiedEditor.bundle.js'
    },
    outDir: path.resolve(__dirname, 'js/editor'),
    emptyOutDir: false,
    minify: true,
    sourcemap: false,
    target: 'es2020',
    rollupOptions: {
      output: {
        codeSplitting: false
      }
    }
  }
});
