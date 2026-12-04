#!/usr/bin/env node
/**
 * Checks the built standalone entry: `y11n-spreadsheet/standalone` resolves to
 * dist/standalone.js, which imports nothing (no bare `lit`, no shared chunk)
 * and exports what a host that loads it lazily needs. Run after `npm run build`.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const fail = (message) => {
  console.error(`check-standalone-dist: ${message}`);
  process.exit(1);
};

let url;
try {
  url = import.meta.resolve('y11n-spreadsheet/standalone');
} catch (e) {
  fail(`y11n-spreadsheet/standalone does not resolve: ${e.message}`);
}
const entry = fileURLToPath(url);
if (!/[\\/]dist[\\/]standalone\.js$/.test(entry)) fail(`y11n-spreadsheet/standalone resolves to ${entry}, not dist/standalone.js`);

const text = readFileSync(entry, 'utf8');
// The build itself refuses a standalone chunk with imports (vite.standalone.config.ts);
// this catches a dist/ built some other way. Module-level import statements start a line.
const statement = text.match(/^\s*(?:import|export\s+\*\s+from|export\s*\{[^}]*\}\s*from)\b.*$/m);
if (statement) fail(`dist/standalone.js imports: ${statement[0].trim()}`);
for (const name of [
  'Y11nSpreadsheet',
  'Y11nFormulaBar',
  'Y11nToolbar',
  'Y11nConditionalFormatDialog',
  'Y11nNameManager',
  'Y11nSheetTabs',
  'parseWorkbook',
  'WorkbookError',
]) {
  if (!new RegExp(`\\b${name}\\b`).test(text.slice(text.lastIndexOf('export')))) fail(`dist/standalone.js does not export ${name}`);
}
console.log('check-standalone-dist: ok');
