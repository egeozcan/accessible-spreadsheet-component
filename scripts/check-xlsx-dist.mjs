#!/usr/bin/env node
/**
 * Checks the built Excel converter: `y11n-spreadsheet/xlsx` resolves through the
 * package's `exports`, loads in plain Node without `lit` or any element, writes
 * and reads a file, is not part of what `index.js` or `engine.js` load, and adds
 * no more than its budget to the engine. Run after `npm run build`.
 */
import { readFileSync } from 'node:fs';
import { basename, dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { gzipSync } from 'node:zlib';

/**
 * Reading and writing together, as built (not minified). A host's bundler drops
 * the half it doesn't import, and minifies: about 40 kB to read, 31 kB to write.
 */
const BUDGET_KB = 64;

const fail = (message) => {
  console.error(`check-xlsx-dist: ${message}`);
  process.exit(1);
};

function entry(name) {
  let url;
  try {
    url = import.meta.resolve(`y11n-spreadsheet${name === 'index' ? '' : `/${name}`}`);
  } catch (e) {
    fail(`${name} does not resolve: ${e.message}`);
  }
  const file = fileURLToPath(url);
  if (basename(file) !== `${name}.js` || basename(dirname(file)) !== 'dist') fail(`${name} resolves to ${file}, not dist/${name}.js`);
  return file;
}

/** Every file an entry loads, now or later. */
function graph(file, allowed) {
  const seen = new Map();
  const queue = [file];
  while (queue.length) {
    const next = queue.pop();
    if (seen.has(next)) continue;
    const text = readFileSync(next, 'utf8');
    seen.set(next, text);
    for (const m of text.matchAll(/(?<![.\w$])(?:from\s*|import\s*\(?\s*)["']([^"'\s]+)["']/g)) {
      if (m[1].startsWith('.')) queue.push(resolve(dirname(next), m[1]));
      else if (!allowed.test(m[1])) fail(`${basename(next)} imports "${m[1]}"`);
    }
  }
  return seen;
}

const xlsx = graph(entry('xlsx'), /^$/);
for (const [file, text] of xlsx) if (/customElements\s*\.\s*define|\bLitElement\b/.test(text)) fail(`${basename(file)} defines custom elements`);

const engine = graph(entry('engine'), /^$/);
const own = [...xlsx.keys()].filter((file) => !engine.has(file));
// What only the converter has
const ofConverter = (text) => text.includes('spreadsheetml/2006/main');
if (!own.some((file) => ofConverter(xlsx.get(file)))) fail('its code is in a chunk the engine loads');
for (const [name, files] of [['engine.js', engine], ['index.js', graph(entry('index'), /^lit(\/|$)/)]]) {
  for (const [file, text] of files) if (ofConverter(text)) fail(`${name} loads it (${basename(file)})`);
}
const size = own.reduce((sum, file) => sum + gzipSync(xlsx.get(file)).length, 0) / 1024;
if (size > BUDGET_KB) fail(`${size.toFixed(1)} kB gzipped beside the engine, more than ${BUDGET_KB}`);

const { readXlsx, writeXlsx, XlsxError } = await import('y11n-spreadsheet/xlsx');
if (typeof globalThis.document !== 'undefined') fail('a DOM was present');
const workbook = { format: 'y11n-workbook', version: 1, sheets: [{ id: 'a', name: 'Sheet1', rows: 5, cols: 2, cells: { '0:0': { rawValue: '2' }, '1:0': { rawValue: '=A1*2' } } }] };
const { bytes } = await writeXlsx(workbook);
const read = await readXlsx(bytes);
if (JSON.stringify(read.workbook) !== JSON.stringify(workbook)) fail(`a workbook came back as ${JSON.stringify(read.workbook)}`);
const refused = await readXlsx(bytes.slice(0, 100)).catch((e) => e);
if (!(refused instanceof XlsxError)) fail('half a file was no XlsxError');

console.log(`check-xlsx-dist: ok (${size.toFixed(1)} kB gzipped beside the engine, budget ${BUDGET_KB})`);
