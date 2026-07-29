# Tesserae.Ooxml.Docx

A [Tesserae](https://github.com/curiosity-ai/tesserae) (Transpose C#-to-JavaScript) wrapper around the
[`@silurus/ooxml`](https://github.com/curiosity-ai/office-open-xml-viewer) **DOCX viewer** — a
**pure-JavaScript (no React/Vue)** Word-document viewer that renders to an HTML `<canvas>` using a
Rust/WebAssembly parser. It exposes a visual Tesserae component (`DocxViewer`) and a headless
document engine (`DocxDocument`).

## Use

```csharp
using Tesserae.Ooxml.Docx;

// Visual viewer (fills its parent, renders into its own canvas):
var viewer = DOCX.Viewer().EnableTextSelection();
document.body.appendChild(viewer.Render());

// Load a file the user picked (an ArrayBuffer), then page through it:
viewer.Load(arrayBuffer, onLoaded: () => Console.WriteLine($"{viewer.PageCount} pages"));
viewer.NextPage();
viewer.FitWidth();
```

The parser runs in an inlined Web Worker (bundled into the JS — no separate worker file), and the
Rust parser ships as a single `.wasm` asset embedded via `tps.json` and fetched at load time. The
wrapper points the viewer at it with the `wasmUrl` option (default `assets/wasm/docx_parser_bg.wasm`,
resolved against the document URL); override with `.WithWasmUrl(...)` if you serve it elsewhere.

## How it's built

Three layers: **(1)** the Rust parser → WASM, **(2)** the `@silurus/ooxml` TypeScript viewer →
a browser-global JS bundle, **(3)** this C# wrapper that embeds both via `tps.json` and drives them
through Transpose `Script.Write`.

```bash
# From the repo root — build the Rust parsers to WASM, then the Vite library bundle
# (produces dist/docx.mjs + dist/docx_parser_bg.wasm). Needs Rust + wasm-pack + Node/pnpm.
pnpm install
pnpm build:wasm       # cargo + wasm-pack --target web  (needs the wasm32-unknown-unknown target)
pnpm build            # vite build -> dist/*.mjs + *_parser_bg.wasm

# Re-bundle this format into the browser-global IIFE + copy the wasm (needs Node):
cd Tesserae.Ooxml.Docx
npm install           # fetches esbuild
npm run bundle        # build/bundle.mjs -> assets/js/ooxml-docx.js (+ .min.js) + assets/wasm/docx_parser_bg.wasm

# Build the NuGet package (also re-runs the bundle step via the BundleOoxmlDocxJs target):
dotnet build Tesserae.Ooxml.Docx
```

The committed `assets/js/*.js` and `assets/wasm/*.wasm` are what `tps.json` embeds, so **the dotnet
build works from the committed assets even without Node or the Rust toolchain**. The csproj's
`BundleOoxmlDocxJs` target regenerates them when Node and the repo `dist/` are available
(no-op-safe otherwise).

> **Note on `wasm-opt`:** upstream the parser crates run `wasm-opt = ["-Oz"]` (via wasm-pack, which
> downloads binaryen). In an environment without that download the WASM is committed unoptimized
> (~1.05–1.1 MB each); a production build with a matching binaryen shrinks it to ~0.6–0.7 MB. The
> unoptimized binary is functionally identical.

## License

Wrapper: MIT © Curiosity GmbH. Bundled viewer (`@silurus/ooxml`): MIT. See the repo `LICENSE`.
