# Tesserae wrappers (C# / Transpose)

This repo ships three [Tesserae](https://github.com/curiosity-ai/tesserae) (Transpose C#-to-JavaScript)
wrapper libraries — **one per Office format** — that let a C# Tesserae app embed the `@silurus/ooxml`
viewers as native components. They are the OOXML-viewer analogue of
[`tesserae-docx`](https://github.com/curiosity-ai/tesserae-docx): a browser-global JS bundle embedded
via `tps.json` and driven from C# through Transpose `Script.Write`. **No React/Vue or any JS UI framework is
bundled** — the viewers are pure TypeScript + Canvas, and the Rust parser runs as WebAssembly in an
inlined Web Worker.

| Project | Component | Host element | Headless engine | Global |
| --- | --- | --- | --- | --- |
| `Tesserae.Ooxml.Docx/` | `DocxViewer` | `<canvas>` | `DocxDocument` | `window.ooxmldocx` |
| `Tesserae.Ooxml.Pptx/` | `PptxViewer` | `<canvas>` | `PptxPresentation` | `window.ooxmlpptx` |
| `Tesserae.Ooxml.Xlsx/` | `XlsxViewer` | container `<div>` | `XlsxWorkbook` | `window.ooxmlxlsx` |

A runnable demo of all three lives in the sibling
[`sample_project_docx_pptx_xlsx`](https://github.com/curiosity-ai/sample_project_docx_pptx_xlsx) repo.

## How each wrapper is built

Three layers: **(1)** the Rust parser → WASM, **(2)** the `@silurus/ooxml` TypeScript viewer → a
browser-global IIFE, **(3)** the C# wrapper that embeds both via `tps.json`.

```bash
# 1. Build the Rust parsers to WASM + the Vite library bundle (produces dist/{docx,pptx,xlsx}.mjs
#    and dist/*_parser_bg.wasm). Needs Rust + the wasm32-unknown-unknown target + wasm-pack + Node/pnpm.
pnpm install
pnpm build:wasm      # cargo + wasm-pack --target web (+ scripts/append-wasm-reinit.mjs)
pnpm build           # vite build

# 2+3. Re-bundle each format into its browser-global IIFE + copy its wasm, then build the NuGet package:
cd Tesserae.Ooxml.Docx && npm install && npm run bundle && cd ..    # -> assets/js/*.js + assets/wasm/*.wasm
dotnet build Tesserae.Ooxml.Docx                                    # also re-runs the bundle step
#   …repeat for Tesserae.Ooxml.Pptx and Tesserae.Ooxml.Xlsx
```

Each wrapper's `build/bundle.mjs` reads that format's `dist/<fmt>.mjs`, wraps it into a single
self-contained IIFE (`window.ooxml<fmt>`) with esbuild, and copies the sibling
`<fmt>_parser_bg.wasm`. The committed `assets/js/*.js` and `assets/wasm/*.wasm` are what `tps.json`
embeds, so **`dotnet build` works from the committed assets even without Node or the Rust
toolchain**; the csproj's `BundleOoxml<Fmt>Js` target regenerates them when Node + the repo `dist/`
are available (no-op-safe otherwise). See each project's `README.md` for the full details.

## Runtime model

- The parse Web Worker is **inlined into the JS bundle** by the upstream Vite build
  (`?worker&inline`), so there is no separate worker file to ship.
- The Rust parser ships as a single **`.wasm` sibling asset**, embedded via `tps.json` and fetched at
  load time. The wrapper passes its path with the viewer's `wasmUrl` option (default
  `assets/wasm/<fmt>_parser_bg.wasm`, resolved against the document URL); override per component with
  `.WithWasmUrl(...)`.
- The IIFE is produced by re-bundling the upstream ESM with `import.meta.url` defined to
  `document.baseURI` (it is used only to derive the default wasm URL, which the wrapper overrides).

> **Note on `wasm-opt`:** the parser crates normally run `wasm-opt = ["-Oz"]` (via wasm-pack, which
> downloads binaryen). In an environment without that download, commit the WASM unoptimized
> (~1.05–1.1 MB each); a build with a matching binaryen shrinks it to ~0.6–0.7 MB. The binary is
> functionally identical either way.

## License

Wrappers: MIT © Curiosity GmbH. `@silurus/ooxml`: MIT.
