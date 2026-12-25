#!/usr/bin/env node
/**
 * Checks the built Excel converter: `y11n-spreadsheet/xlsx` resolves through the
 * package's `exports`, loads in plain Node without `lit` or any element, writes
 * and reads a file, is not part of what `index.js` or `engine.js` load, and that
 * reading and writing each load no more than their budget. Run after `npm run build`.
 */
import { readFileSync } from 'node:fs';
import { basename, dirname, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { gzipSync } from 'node:zlib';

/**
 * What one call loads: `xlsx.js` and everything it imports, and the chunk that
 * `readXlsx()` or `writeXlsx()` imports when it is called with everything that
 * chunk imports; each file gzipped by itself, as built (a host's bundler
 * minifies, so its users load less). Files that `engine.js` loads too are not
 * counted: who has the grid has them already. What both halves need is counted
 * in each, so the two numbers don't add up to the size of the converter.
 * Messages in another language than English are loaded beside it, 3 kB. The
 * writer has a table of what every function of Excel takes, 3 kB too.
 */
const BUDGETS_KB = { read: 59, write: 50 };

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

/** Every file an entry loads, now or, unless told otherwise, later. */
function graph(file, allowed, { later = true } = {}) {
  const seen = new Map();
  const queue = [file];
  while (queue.length) {
    const next = queue.pop();
    if (seen.has(next)) continue;
    const text = readFileSync(next, 'utf8');
    seen.set(next, text);
    for (const m of text.matchAll(/(?<![.\w$])(?:from\s*|import\s*(\(?)\s*)["']([^"'\s]+)["']/g)) {
      if (!later && m[1]) continue;
      if (m[2].startsWith('.')) queue.push(resolve(dirname(next), m[2]));
      else if (!allowed.test(m[2])) fail(`${basename(next)} imports "${m[2]}"`);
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

const main = entry('xlsx');
const atOnce = graph(main, /^$/, { later: false });
const halves = {};
for (const m of xlsx.get(main).matchAll(/import\(\s*["'](\.[^"']+)["']\s*\)/g)) {
  const file = resolve(dirname(main), m[1]);
  const { readBook, writeBook } = await import(pathToFileURL(file).href);
  if (readBook && writeBook) fail(`${basename(file)} reads and writes`);
  if (readBook || writeBook) halves[readBook ? 'read' : 'write'] = file;
}
const sizes = Object.entries(BUDGETS_KB).map(([half, budget]) => {
  if (!halves[half]) fail(`the entry has no chunk to ${half} with`);
  if (atOnce.has(halves[half])) fail(`the entry loads what it needs to ${half} at once`);
  const files = new Map([...atOnce, ...graph(halves[half], /^$/)]);
  for (const other of Object.values(halves)) if (other !== halves[half] && files.has(other)) fail(`to ${half}, ${basename(other)} is loaded too`);
  const bytes = [...files].filter(([file]) => !engine.has(file)).reduce((sum, [, text]) => sum + gzipSync(text).length, 0);
  const size = (bytes / 1024).toFixed(1);
  if (bytes > budget * 1024) fail(`to ${half}, ${size} kB gzipped are loaded beside the engine, more than ${budget}`);
  return `${half} ${size} kB of ${budget}`;
});

const { readXlsx, writeXlsx, XlsxError } = await import('y11n-spreadsheet/xlsx');
if (typeof globalThis.document !== 'undefined') fail('a DOM was present');
const workbook = { format: 'y11n-workbook', version: 1, sheets: [{ id: 'a', name: 'Sheet1', rows: 5, cols: 2, cells: { '0:0': { rawValue: '2' }, '1:0': { rawValue: '=A1*2' } } }] };
const { bytes } = await writeXlsx(workbook, { keepDetails: true });
const read = await readXlsx(bytes);
if (JSON.stringify(read.workbook) !== JSON.stringify(workbook)) fail(`a workbook came back as ${JSON.stringify(read.workbook)}`);
const refused = await readXlsx(bytes.slice(0, 100)).catch((e) => e);
if (!(refused instanceof XlsxError)) fail('half a file was no XlsxError');

console.log(`check-xlsx-dist: ok (gzipped, beside the engine: ${sizes.join(', ')})`);
