// `y11n-spreadsheet/standalone`: everything `y11n-spreadsheet` exports, as one
// file with Lit inside it. For a page that loads the grid lazily from a bundle
// that already has its own copy of Lit, where a shared `lit` import would pull
// the page's entry chunk in a second time. Built by vite.standalone.config.ts.
export * from './index.js';
