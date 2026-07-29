using System;
using Transpose;
using Tesserae;
using static Transpose.Core.dom;
using static Tesserae.UI;

namespace Tesserae.Ooxml.Pptx
{
    /// <summary>
    /// A Tesserae component that embeds the <see href="https://github.com/curiosity-ai/office-open-xml-viewer">@silurus/ooxml</see>
    /// PPTX viewer — a <b>pure-JavaScript (no React/Vue)</b> PowerPoint-presentation viewer that renders
    /// slides to an HTML <c>&lt;canvas&gt;</c> using a Rust/WebAssembly parser. The viewer engine and its parser (run in
    /// an inlined Web Worker) are bundled with this package as a browser-global script
    /// (<c>window.ooxmlpptx</c>) and embedded via <c>tps.json</c>; the Rust parser ships as a sibling
    /// <c>.wasm</c> asset fetched at load time (see <see cref="WithWasmUrl(string)"/>).
    ///
    /// The viewer instance is created lazily once the component is mounted into the DOM.
    /// </summary>
    [Transpose.Name("ooxml.PptxViewer")]
    public class PptxViewer : IComponent
    {
        // The canvas the viewer renders into; the JS viewer reparents it into its own wrapper.
        private readonly HTMLCanvasElement _canvas;
        // The host element that owns the canvas and fills its parent.
        private readonly HTMLElement _host;

        // The live `PptxViewer` JS instance (null until mounted).
        private object _viewer;

        // Configuration captured before the viewer exists.
        private string _wasmUrl = "assets/wasm/pptx_parser_bg.wasm";
        private bool _enableTextSelection = false;
        private bool _enableMediaPlayback = false;
        private object _initialBuffer;   // ArrayBuffer to load on mount
        private string _initialUrl;      // URL to load on mount

        private Action<int, int> _onSlideChange;
        private Action<object> _onError;
        private Action _onReady;

        /// <summary>Gets the underlying <c>PptxViewer</c> JS instance (or <c>null</c> before mount).</summary>
        public object Viewer => _viewer;

        /// <summary>Initializes a new viewer that fills its parent.</summary>
        public PptxViewer()
        {
            _canvas = new HTMLCanvasElement();
            _canvas.style.display = "block";

            _host = Div(Att("tss-ooxml-pptx-host"));
            _host.style.flexGrow = "1";
            _host.style.minHeight = "0";
            _host.style.width = "100%";
            _host.style.overflow = "auto";
            _host.appendChild(_canvas);

            DomObserver.WhenMounted(_host, OnMounted);
            DomObserver.WhenRemoved(_host, OnRemoved);
        }

        // ── Configuration (call before the viewer is mounted) ──────────────────────

        /// <summary>Overrides the URL the parser WASM is fetched from (default <c>assets/wasm/pptx_parser_bg.wasm</c>, resolved against the document URL).</summary>
        public PptxViewer WithWasmUrl(string url) { _wasmUrl = url; return this; }

        /// <summary>Adds a transparent text-selection overlay so the browser's native text selection works on slide content.</summary>
        public PptxViewer EnableTextSelection(bool enable = true) { _enableTextSelection = enable; return this; }

        /// <summary>Enables interactive audio/video playback so media elements on slides become clickable with play/pause chrome.</summary>
        public PptxViewer EnableMediaPlayback(bool enable = true) { _enableMediaPlayback = enable; return this; }

        /// <summary>Loads a PPTX file (an <c>ArrayBuffer</c>) on mount (or immediately if already mounted).</summary>
        public PptxViewer With(object arrayBuffer)
        {
            if (_viewer != null) Load(arrayBuffer);
            else { _initialBuffer = arrayBuffer; _initialUrl = null; }
            return this;
        }

        /// <summary>Loads a PPTX file from a URL on mount (or immediately if already mounted).</summary>
        public PptxViewer WithUrl(string url)
        {
            if (_viewer != null) LoadUrl(url);
            else { _initialUrl = url; _initialBuffer = null; }
            return this;
        }

        /// <summary>Registers a callback invoked when a slide finishes rendering (index, total).</summary>
        public PptxViewer OnSlideChange(Action<int, int> handler) { _onSlideChange = handler; return this; }

        /// <summary>Registers a callback invoked on parse or render errors.</summary>
        public PptxViewer OnError(Action<object> handler) { _onError = handler; return this; }

        /// <summary>Registers a callback invoked once the viewer has mounted and is ready.</summary>
        public PptxViewer OnReady(Action handler)
        {
            _onReady = handler;
            if (_viewer != null) handler?.Invoke();
            return this;
        }

        // ── Presentation I/O ─────────────────────────────────────────────────────────

        /// <summary>Loads a PPTX file (an <c>ArrayBuffer</c>) into the viewer.</summary>
        public PptxViewer Load(object arrayBuffer, Action onLoaded = null)
        {
            if (_viewer == null) { _initialBuffer = arrayBuffer; _initialUrl = null; return this; }
            Action done = () => onLoaded?.Invoke();
            Script.Write(
                "{0}.load({1}).then(function(){ {2}(); }).catch(function(e){ console.error('pptx load failed', e); })",
                _viewer, arrayBuffer, done);
            return this;
        }

        /// <summary>Loads a PPTX file from a URL into the viewer.</summary>
        public PptxViewer LoadUrl(string url, Action onLoaded = null)
        {
            if (_viewer == null) { _initialUrl = url; _initialBuffer = null; return this; }
            Action done = () => onLoaded?.Invoke();
            Script.Write(
                "{0}.load({1}).then(function(){ {2}(); }).catch(function(e){ console.error('pptx load failed', e); })",
                _viewer, url, done);
            return this;
        }

        // ── Navigation ───────────────────────────────────────────────────────────

        /// <summary>Advances to the next slide.</summary>
        public PptxViewer NextSlide() { if (_viewer != null) Script.Write("{0}.nextSlide()", _viewer); return this; }
        /// <summary>Goes back to the previous slide.</summary>
        public PptxViewer PrevSlide() { if (_viewer != null) Script.Write("{0}.prevSlide()", _viewer); return this; }
        /// <summary>Jumps to a zero-based slide index.</summary>
        public PptxViewer GoToSlide(int index) { if (_viewer != null) Script.Write("{0}.goToSlide({1})", _viewer, index); return this; }

        /// <summary>Total slide count (0 before a presentation loads).</summary>
        public int SlideCount => _viewer == null ? 0 : Script.Write<int>("{0}.slideCount", _viewer);
        /// <summary>Current zero-based slide index (0 before a presentation loads).</summary>
        public int SlideIndex => _viewer == null ? 0 : Script.Write<int>("{0}.slideIndex", _viewer);
        /// <summary>Number of non-hidden slides (the absolute <see cref="SlideCount"/> is unchanged).</summary>
        public int VisibleSlideCount => _viewer == null ? 0 : Script.Write<int>("{0}.visibleSlideCount", _viewer);

        /// <summary>Speaker-notes text for a zero-based slide index (empty when the slide has no notes or nothing is loaded).</summary>
        public string GetNotes(int index) => _viewer == null ? null : Script.Write<string>("{0}.getNotes({1})", _viewer, index);

        /// <summary>Sets how hidden slides (<c>&lt;p:sld show="0"&gt;</c>) are presented: <c>"show"</c>, <c>"skip"</c>, or <c>"dim"</c>.</summary>
        public PptxViewer SetHiddenSlideMode(string mode) { if (_viewer != null) Script.Write("{0}.setHiddenSlideMode({1})", _viewer, mode); return this; }

        // ── Zoom (ZoomableViewer) ───────────────────────────────────────────────────

        /// <summary>Sets the absolute zoom factor (<c>1</c> = 100%), clamped to the viewer's range.</summary>
        public PptxViewer SetScale(double scale) { if (_viewer != null) Script.Write("{0}.setScale({1})", _viewer, scale); return this; }
        /// <summary>Steps up to the next larger zoom rung.</summary>
        public PptxViewer ZoomIn() { if (_viewer != null) Script.Write("{0}.zoomIn()", _viewer); return this; }
        /// <summary>Steps down to the next smaller zoom rung.</summary>
        public PptxViewer ZoomOut() { if (_viewer != null) Script.Write("{0}.zoomOut()", _viewer); return this; }
        /// <summary>Fits the slide width to the container.</summary>
        public PptxViewer FitWidth() { if (_viewer != null) Script.Write("{0}.fitWidth()", _viewer); return this; }
        /// <summary>Fits the whole slide to the container.</summary>
        public PptxViewer FitPage() { if (_viewer != null) Script.Write("{0}.fitPage()", _viewer); return this; }
        /// <summary>Returns the current zoom factor (<c>1</c> = 100%).</summary>
        public double GetScale() => _viewer == null ? 1 : Script.Write<double>("{0}.getScale()", _viewer);

        // ── Find ─────────────────────────────────────────────────────────────────

        /// <summary>Clears the current find highlights.</summary>
        public PptxViewer ClearFind() { if (_viewer != null) Script.Write("{0}.clearFind()", _viewer); return this; }

        // ── Mount / internals ──────────────────────────────────────────────────────

        private void OnMounted()
        {
            try
            {
                var opts = Script.Write<object>("{}");
                Script.Write("{0}.wasmUrl = {1}", opts, _wasmUrl);
                if (_enableTextSelection) Script.Write("{0}.enableTextSelection = true", opts);
                if (_enableMediaPlayback) Script.Write("{0}.enableMediaPlayback = true", opts);

                if (_onSlideChange != null)
                {
                    Action<int, int> onSlide = (i, t) => { _onSlideChange?.Invoke(i, t); };
                    Script.Write("{0}.onSlideChange = function(i, t){ {1}(i, t); }", opts, onSlide);
                }
                if (_onError != null)
                {
                    Action<object> onErr = e => { _onError?.Invoke(e); };
                    Script.Write("{0}.onError = function(e){ {1}(e); }", opts, onErr);
                }

                _viewer = Script.Write<object>("new globalThis.ooxmlpptx.PptxViewer({0}, {1})", _canvas, opts);

                if (_initialBuffer != null) Load(_initialBuffer);
                else if (!string.IsNullOrEmpty(_initialUrl)) LoadUrl(_initialUrl);

                _onReady?.Invoke();
            }
            catch (Exception e)
            {
                System.Console.WriteLine("Failed to initialize PptxViewer: " + e.Message);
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
