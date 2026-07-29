using System;
using Transpose;
using Tesserae;
using static Transpose.Core.dom;
using static Tesserae.UI;

namespace Tesserae.Ooxml.Docx
{
    /// <summary>
    /// A Tesserae component that embeds the <see href="https://github.com/curiosity-ai/office-open-xml-viewer">@silurus/ooxml</see>
    /// DOCX viewer — a <b>pure-JavaScript (no React/Vue)</b> Word-document viewer that renders to an
    /// HTML <c>&lt;canvas&gt;</c> using a Rust/WebAssembly parser. The viewer engine and its parser (run in
    /// an inlined Web Worker) are bundled with this package as a browser-global script
    /// (<c>window.ooxmldocx</c>) and embedded via <c>tps.json</c>; the Rust parser ships as a sibling
    /// <c>.wasm</c> asset fetched at load time (see <see cref="WithWasmUrl(string)"/>).
    ///
    /// The viewer instance is created lazily once the component is mounted into the DOM.
    /// </summary>
    [Transpose.Name("ooxml.DocxViewer")]
    public class DocxViewer : IComponent
    {
        // The canvas the viewer renders into; the JS viewer reparents it into its own wrapper.
        private readonly HTMLCanvasElement _canvas;
        // The host element that owns the canvas and fills its parent.
        private readonly HTMLElement _host;

        // The live `DocxViewer` JS instance (null until mounted).
        private object _viewer;

        // Configuration captured before the viewer exists.
        private string _wasmUrl = "assets/wasm/docx_parser_bg.wasm";
        private bool _enableTextSelection = false;
        private object _initialBuffer;   // ArrayBuffer to load on mount
        private string _initialUrl;      // URL to load on mount

        private Action<int, int> _onPageChange;
        private Action<object> _onError;
        private Action _onReady;

        /// <summary>Gets the underlying <c>DocxViewer</c> JS instance (or <c>null</c> before mount).</summary>
        public object Viewer => _viewer;

        /// <summary>Initializes a new viewer that fills its parent.</summary>
        public DocxViewer()
        {
            _canvas = new HTMLCanvasElement();
            _canvas.style.display = "block";

            _host = Div(Att("tss-ooxml-docx-host"));
            _host.style.flexGrow = "1";
            _host.style.minHeight = "0";
            _host.style.width = "100%";
            _host.style.overflow = "auto";
            _host.appendChild(_canvas);

            DomObserver.WhenMounted(_host, OnMounted);
            DomObserver.WhenRemoved(_host, OnRemoved);
        }

        // ── Configuration (call before the viewer is mounted) ──────────────────────

        /// <summary>Overrides the URL the parser WASM is fetched from (default <c>assets/wasm/docx_parser_bg.wasm</c>, resolved against the document URL).</summary>
        public DocxViewer WithWasmUrl(string url) { _wasmUrl = url; return this; }

        /// <summary>Adds a transparent text-selection overlay so the browser's native text selection works on document content.</summary>
        public DocxViewer EnableTextSelection(bool enable = true) { _enableTextSelection = enable; return this; }

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) on mount (or immediately if already mounted).</summary>
        public DocxViewer With(object arrayBuffer)
        {
            if (_viewer != null) Load(arrayBuffer);
            else { _initialBuffer = arrayBuffer; _initialUrl = null; }
            return this;
        }

        /// <summary>Loads a DOCX file from a URL on mount (or immediately if already mounted).</summary>
        public DocxViewer WithUrl(string url)
        {
            if (_viewer != null) LoadUrl(url);
            else { _initialUrl = url; _initialBuffer = null; }
            return this;
        }

        /// <summary>Registers a callback invoked when a page finishes rendering (index, total).</summary>
        public DocxViewer OnPageChange(Action<int, int> handler) { _onPageChange = handler; return this; }

        /// <summary>Registers a callback invoked on parse or render errors.</summary>
        public DocxViewer OnError(Action<object> handler) { _onError = handler; return this; }

        /// <summary>Registers a callback invoked once the viewer has mounted and is ready.</summary>
        public DocxViewer OnReady(Action handler)
        {
            _onReady = handler;
            if (_viewer != null) handler?.Invoke();
            return this;
        }

        // ── Document I/O ───────────────────────────────────────────────────────────

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) into the viewer.</summary>
        public DocxViewer Load(object arrayBuffer, Action onLoaded = null)
        {
            if (_viewer == null) { _initialBuffer = arrayBuffer; _initialUrl = null; return this; }
            Action done = () => onLoaded?.Invoke();
            Script.Write(
                "{0}.load({1}).then(function(){ {2}(); }).catch(function(e){ console.error('docx load failed', e); })",
                _viewer, arrayBuffer, done);
            return this;
        }

        /// <summary>Loads a DOCX file from a URL into the viewer.</summary>
        public DocxViewer LoadUrl(string url, Action onLoaded = null)
        {
            if (_viewer == null) { _initialUrl = url; _initialBuffer = null; return this; }
            Action done = () => onLoaded?.Invoke();
            Script.Write(
                "{0}.load({1}).then(function(){ {2}(); }).catch(function(e){ console.error('docx load failed', e); })",
                _viewer, url, done);
            return this;
        }

        // ── Navigation ───────────────────────────────────────────────────────────

        /// <summary>Advances to the next page.</summary>
        public DocxViewer NextPage() { if (_viewer != null) Script.Write("{0}.nextPage()", _viewer); return this; }
        /// <summary>Goes back to the previous page.</summary>
        public DocxViewer PrevPage() { if (_viewer != null) Script.Write("{0}.prevPage()", _viewer); return this; }
        /// <summary>Jumps to a zero-based page index.</summary>
        public DocxViewer GoToPage(int index) { if (_viewer != null) Script.Write("{0}.goToPage({1})", _viewer, index); return this; }

        /// <summary>Total page count (0 before a document loads).</summary>
        public int PageCount => _viewer == null ? 0 : Script.Write<int>("{0}.pageCount", _viewer);
        /// <summary>Current zero-based page index (0 before a document loads).</summary>
        public int CurrentPage => _viewer == null ? 0 : Script.Write<int>("{0}.currentPage", _viewer);

        // ── Zoom (ZoomableViewer) ───────────────────────────────────────────────────

        /// <summary>Sets the absolute zoom factor (<c>1</c> = 100%), clamped to the viewer's range.</summary>
        public DocxViewer SetScale(double scale) { if (_viewer != null) Script.Write("{0}.setScale({1})", _viewer, scale); return this; }
        /// <summary>Steps up to the next larger zoom rung.</summary>
        public DocxViewer ZoomIn() { if (_viewer != null) Script.Write("{0}.zoomIn()", _viewer); return this; }
        /// <summary>Steps down to the next smaller zoom rung.</summary>
        public DocxViewer ZoomOut() { if (_viewer != null) Script.Write("{0}.zoomOut()", _viewer); return this; }
        /// <summary>Fits the page width to the container.</summary>
        public DocxViewer FitWidth() { if (_viewer != null) Script.Write("{0}.fitWidth()", _viewer); return this; }
        /// <summary>Fits the whole page to the container.</summary>
        public DocxViewer FitPage() { if (_viewer != null) Script.Write("{0}.fitPage()", _viewer); return this; }
        /// <summary>Returns the current zoom factor (<c>1</c> = 100%).</summary>
        public double GetScale() => _viewer == null ? 1 : Script.Write<double>("{0}.getScale()", _viewer);

        // ── Find ─────────────────────────────────────────────────────────────────

        /// <summary>Clears the current find highlights.</summary>
        public DocxViewer ClearFind() { if (_viewer != null) Script.Write("{0}.clearFind()", _viewer); return this; }

        // ── Mount / internals ──────────────────────────────────────────────────────

        private void OnMounted()
        {
            try
            {
                var opts = Script.Write<object>("{}");
                Script.Write("{0}.wasmUrl = {1}", opts, _wasmUrl);
                if (_enableTextSelection) Script.Write("{0}.enableTextSelection = true", opts);

                if (_onPageChange != null)
                {
                    Action<int, int> onPage = (i, t) => { _onPageChange?.Invoke(i, t); };
                    Script.Write("{0}.onPageChange = function(i, t){ {1}(i, t); }", opts, onPage);
                }
                if (_onError != null)
                {
                    Action<object> onErr = e => { _onError?.Invoke(e); };
                    Script.Write("{0}.onError = function(e){ {1}(e); }", opts, onErr);
                }

                _viewer = Script.Write<object>("new globalThis.ooxmldocx.DocxViewer({0}, {1})", _canvas, opts);

                if (_initialBuffer != null) Load(_initialBuffer);
                else if (!string.IsNullOrEmpty(_initialUrl)) LoadUrl(_initialUrl);

                _onReady?.Invoke();
            }
            catch (Exception e)
            {
                System.Console.WriteLine("Failed to initialize DocxViewer: " + e.Message);
            }
        }

        private void OnRemoved()
        {
            if (_viewer != null)
            {
                try { Script.Write("{0}.destroy()", _viewer); } catch { }
                _viewer = null;
            }
        }

        public HTMLElement Render() => _host;
    }
}
