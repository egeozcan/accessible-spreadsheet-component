// Builds e2e/csp/ for production and serves it with a strict
// Content-Security-Policy, for e2e/csp.spec.ts (Playwright starts it as a
// webServer). The Vite dev server can't be used: it injects <style> tags and
// sends no CSP. Usage: node scripts/csp-server.mjs [port]
import { createServer } from 'node:http';
import { readFile } from 'node:fs/promises';
import { dirname, extname, join, normalize, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'vite';

const CSP = "default-src 'self'; script-src 'self'; style-src 'self'";
const port = Number(process.argv[2] ?? 4174);
const repo = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const root = join(repo, 'e2e/csp');
// A fixed place, rebuilt on every start: Playwright may kill the server without letting it clean up
const outDir = join(repo, 'node_modules/.cache/y11n-csp');
const types = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.svg': 'image/svg+xml',
};

await build({ configFile: false, root, logLevel: 'warn', build: { outDir, emptyOutDir: true } });

const server = createServer(async (req, res) => {
  const path = normalize(decodeURIComponent(new URL(req.url ?? '/', 'http://x').pathname));
  const file = join(outDir, path === '/' ? 'index.html' : path);
  if (!file.startsWith(outDir)) {
    res.writeHead(403).end();
    return;
  }
  try {
    const body = await readFile(file);
    res.writeHead(200, { 'Content-Type': types[extname(file)] ?? 'application/octet-stream', 'Content-Security-Policy': CSP });
    res.end(body);
  } catch {
    res.writeHead(404, { 'Content-Security-Policy': CSP }).end();
  }
});

server.listen(port, () => console.log(`CSP test page on http://localhost:${port}/`));
