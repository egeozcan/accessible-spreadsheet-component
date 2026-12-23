import { defineConfig } from 'vite';
import { resolve, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));

// A separate single-entry build, so `dist/standalone.js` shares no chunk with
// `index.js` or `engine.js` and imports nothing: Lit is bundled, not external.
// Runs after the main build, into the same dist/ (scripts/check-standalone-dist.mjs checks it).
export default defineConfig({
  build: {
    emptyOutDir: false,
    lib: {
      entry: { standalone: resolve(__dirname, 'src/standalone.ts') },
      formats: ['es'],
      fileName: (_format, name) => `${name}.js`,
    },
    rolldownOptions: {
      output: {
        codeSplitting: false,
      },
    },
  },
  plugins: [
    {
      name: 'standalone-imports-nothing',
      generateBundle(_options, bundle) {
        const chunks = Object.values(bundle).filter((file) => file.type === 'chunk');
        if (chunks.length !== 1) this.error(`expected one chunk, got ${chunks.map((c) => c.fileName).join(', ')}`);
        const [chunk] = chunks;
        // Modules the grid imports when they are needed are in the chunk itself
        const imports = [...chunk.imports, ...chunk.dynamicImports].filter((file) => file !== chunk.fileName);
        if (imports.length > 0) this.error(`${chunk.fileName} imports ${imports.join(', ')}`);
      },
    },
  ],
});
