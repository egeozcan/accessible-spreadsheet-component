import { defineConfig } from 'vite';
import { resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));

export default defineConfig({
  build: {
    lib: {
      // `engine` is the DOM-free entry (`y11n-spreadsheet/engine`), `chart` only `<y11n-chart>`, `xlsx` the Excel converter; what they share goes into chunks/
      entry: {
        index: resolve(__dirname, 'src/index.ts'),
        engine: resolve(__dirname, 'src/engine.ts'),
        chart: resolve(__dirname, 'src/chart.ts'),
        xlsx: resolve(__dirname, 'src/xlsx.ts'),
      },
      formats: ['es'],
      fileName: (_format, name) => `${name}.js`,
    },
    rolldownOptions: {
      external: /^lit/,
      output: {
        chunkFileNames: 'chunks/[name]-[hash].js',
      },
    },
  },
  test: {
    exclude: ['e2e/**', 'node_modules/**', '.claude/**'],
  },
});
