#!/usr/bin/env node
/**
 * Checks the built chart entry: `y11n-spreadsheet/chart` resolves through the
 * package's `exports`, registers `<y11n-chart>` and nothing else, and does not
 * load the grid, its messages or the formula engine. Run after `npm run build`.
 */
import { readFileSync } from 'node:fs';
import { basename, dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { gzipSync } from 'node:zlib';

/** Without Lit, gzipped file by file */
const BUDGET_KB = 41;

const fail = (message) => {
  console.error(`check-chart-dist: ${message}`);
  process.exit(1);
};

let url;
try {
  url = import.meta.resolve('y11n-spreadsheet/chart');
} catch (e) {
  fail(`y11n-spreadsheet/chart does not resolve: ${e.message}`);
}
const entry = fileURLToPath(url);
if (!/[\\/]dist[\\/]chart\.js$/.test(entry)) fail(`y11n-spreadsheet/chart resolves to ${entry}, not dist/chart.js`);

const seen = new Set();
const queue = [entry];
let size = 0;
while (queue.length) {
  const file = queue.pop();
  if (seen.has(file)) continue;
  seen.add(file);
  const text = readFileSync(file, 'utf8');
  size += gzipSync(text).length;
  if (/^(index|engine)\.js$/.test(basename(file))) fail(`it loads ${basename(file)}`);
  // What only the grid and the engine have
  if (/\bSUMIFS\b/.test(text)) fail(`${basename(file)} holds the formula engine`);
  for (const m of text.matchAll(/(?<![.\w$])(?:from\s*|import\s*\(?\s*)["']([^"'\s]+)["']/g)) {
    const spec = m[1];
    if (spec.startsWith('.')) queue.push(resolve(dirname(file), spec));
    else if (!/^lit(\/|$)/.test(spec)) fail(`${basename(file)} imports "${spec}"`);
  }
}

const kB = size / 1024;
if (kB > BUDGET_KB) fail(`${kB.toFixed(1)} kB gzipped without lit, more than ${BUDGET_KB}`);

// Lit's own server shims are enough to define an element in plain Node
const defined = new Map();
globalThis.HTMLElement ??= class {};
globalThis.customElements ??= { get: (name) => defined.get(name), define: (name, element) => void defined.set(name, element) };
const { Y11nChart } = await import('y11n-spreadsheet/chart');
if (defined.get('y11n-chart') !== Y11nChart) fail('it does not register <y11n-chart>');
if (defined.size !== 1) fail(`it also registers ${[...defined.keys()].filter((name) => name !== 'y11n-chart').join(', ')}`);

console.log(`check-chart-dist: ok (${seen.size} files, ${kB.toFixed(1)} kB gzipped without lit)`);
