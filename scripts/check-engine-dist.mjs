#!/usr/bin/env node
/**
 * Checks the built engine entry the way a server uses it: `y11n-spreadsheet/engine`
 * resolved through the package's `exports` (also with `import.meta.resolve`, as a
 * worker loading it from eval'd source does) and imported in plain Node, without a
 * DOM. Its static import graph in dist/ must not reach `lit` or define elements.
 * Run after `npm run build`.
 */
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const fail = (message) => {
  console.error(`check-engine-dist: ${message}`);
  process.exit(1);
};

let url;
try {
  url = import.meta.resolve('y11n-spreadsheet/engine');
} catch (e) {
  fail(`y11n-spreadsheet/engine does not resolve: ${e.message}`);
}
const entry = fileURLToPath(url);
if (!/[\\/]dist[\\/]engine\.js$/.test(entry)) fail(`y11n-spreadsheet/engine resolves to ${entry}, not dist/engine.js`);

// Everything the entry loads, and nothing of Lit or the components
const seen = new Set();
const queue = [entry];
while (queue.length) {
  const file = queue.pop();
  if (seen.has(file)) continue;
  seen.add(file);
  const text = readFileSync(file, 'utf8');
  if (/customElements\s*\.\s*define|\bLitElement\b/.test(text)) fail(`${file} defines custom elements`);
  for (const m of text.matchAll(/(?:\bfrom\s*|\bimport\s*\(?\s*)["']([^"']+)["']/g)) {
    const spec = m[1];
    if (!spec.startsWith('.')) fail(`${file} imports "${spec}"`);
    queue.push(resolve(dirname(file), spec));
  }
}

const engine = await import('y11n-spreadsheet/engine');
if (typeof globalThis.document !== 'undefined') fail('a DOM was present');

const cells = (entries) =>
  new Map(Object.entries(entries).map(([key, rawValue]) => [key, { rawValue, displayValue: '', type: 'text' }]));
const formula = new engine.FormulaEngine();
formula.setData(cells({ '0:0': '2', '1:0': '3', '2:0': '=SUM(A1:A2)*2' }));
formula.recalculate();
const shown = formula.getSheetData().get('2:0')?.displayValue;
if (shown !== '10') fail(`=SUM(A1:A2)*2 gave ${JSON.stringify(shown)}, expected "10"`);

console.log(`check-engine-dist: ok (${seen.size} files, ${Object.keys(engine).length} exports)`);
