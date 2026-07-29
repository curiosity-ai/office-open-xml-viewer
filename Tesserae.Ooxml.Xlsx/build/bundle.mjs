/*
 * Bundles the framework-agnostic @silurus/ooxml XLSX viewer (Rust/WASM parser +
 * Canvas renderer) into a browser-global JavaScript file that the Transpose/Tesserae
 * Tesserae.Ooxml.Xlsx wrapper embeds as a resource.
 *
 *   assets/js/ooxml-xlsx.js       the XlsxViewer + XlsxWorkbook engine
 *                                 -> window.ooxmlxlsx
 *   assets/js/ooxml-xlsx.min.js   (minified; H5 picks the readable variant for
 *                                 Debug builds and the minified one for Release)
 *   assets/wasm/xlsx_parser_bg.wasm   the Rust parser, fetched at runtime via the
 *                                     `wasmUrl` load option (see XlsxViewer.cs)
 *
 * There is NO JavaScript UI framework (React/Vue) anywhere in the bundle — the
 * viewer is pure TypeScript + Canvas 2D, and the parse Web Worker is inlined into
 * the bundle by the upstream Vite build (`?worker&inline`), so the only external
 * asset is the one `.wasm` file.
 *
 * INPUT: the upstream Vite library output at `<repo>/dist/xlsx.mjs` (+ the sibling
 * `xlsx_parser_bg.wasm`). Regenerate it from the repo root with:
 *
 *     pnpm install && pnpm build:wasm && pnpm build
 *
 * esbuild then re-bundles that ESM entry into a single self-contained IIFE global.
 * `import.meta.url` (used by the main thread only to derive the DEFAULT wasm URL)
 * is defined to `document.baseURI`; the wrapper always passes an explicit
 * `wasmUrl`, so that default is never actually taken.
 *
 * Run with:  npm run bundle   (from the Tesserae.Ooxml.Xlsx/ folder)
 */
import { build } from 'esbuild';
import { fileURLToPath } from 'node:url';
import { dirname, resolve } from 'node:path';
import { copyFileSync, mkdirSync } from 'node:fs';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');
const distDir = resolve(repoRoot, 'dist');
const entry = resolve(distDir, 'xlsx.mjs');
const jsOut = resolve(here, '../assets/js');
const wasmOut = resolve(here, '../assets/wasm');

const banner = {
  js: '/* @silurus/ooxml XLSX viewer — bundled for the Tesserae.Ooxml.Xlsx wrapper. Exposed as window.ooxmlxlsx. */',
};

const common = {
  bundle: true,
  format: 'iife',
  globalName: 'ooxmlxlsx',
  target: 'es2020',
  legalComments: 'none',
  logLevel: 'info',
  banner,
  entryPoints: [entry],
  // The main thread derives the DEFAULT parser-WASM URL from `import.meta.url`,
  // which does not exist in an IIFE. The wrapper always passes an explicit
  // `wasmUrl`, so resolve the default against the document base to keep the
  // top-level `new URL(...)` from throwing.
  define: { 'import.meta.url': 'document.baseURI' },
};

mkdirSync(jsOut, { recursive: true });
mkdirSync(wasmOut, { recursive: true });

await build({ ...common, outfile: resolve(jsOut, 'ooxml-xlsx.js'), minify: false });
await build({ ...common, outfile: resolve(jsOut, 'ooxml-xlsx.min.js'), minify: true });

copyFileSync(resolve(distDir, 'xlsx_parser_bg.wasm'), resolve(wasmOut, 'xlsx_parser_bg.wasm'));

console.log('ooxml-xlsx bundled -> assets/js/ooxml-xlsx.js (+ .min.js) + assets/wasm/xlsx_parser_bg.wasm');
