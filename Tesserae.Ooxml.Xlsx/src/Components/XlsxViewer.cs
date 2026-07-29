using System;
using Transpose;
using Tesserae;
using static Transpose.Core.dom;
using static Tesserae.UI;

namespace Tesserae.Ooxml.Xlsx
{
    /// <summary>
    /// A Tesserae component that embeds the <see href="https://github.com/curiosity-ai/office-open-xml-viewer">@silurus/ooxml</see>
    /// XLSX viewer — a <b>pure-JavaScript (no React/Vue)</b> Excel-spreadsheet viewer that renders to an
    /// HTML <c>&lt;canvas&gt;</c> using a Rust/WebAssembly parser. The viewer engine and its parser (run in
    /// an inlined Web Worker) are bundled with this package as a browser-global script
    /// (<c>window.ooxmlxlsx</c>) and embedded via <c>tps.json</c>; the Rust parser ships as a sibling
    /// <c>.wasm</c> asset fetched at load time (see <see cref="WithWasmUrl(string)"/>).
    ///
    /// Unlike a page-based document viewer, the XLSX viewer is <b>container-based</b>: it is handed the
    /// host element and builds its OWN canvas, sheet-tab bar, and scrollbars inside it — so this
    /// component does not create an inner canvas, it just hands the JS viewer its host <c>&lt;div&gt;</c>.
    ///
    /// The viewer instance is created lazily once the component is mounted into the DOM.
    /// </summary>
    [Transpose.Name("ooxml.XlsxViewer")]
    public class XlsxViewer : IComponent
    {
        // The host element handed to the JS viewer; the viewer builds its own canvas + tab bar
        // + scrollbars inside it. It fills its parent.
        private readonly HTMLElement _host;

        // The live `XlsxViewer` JS instance (null until mounted).
        private object _viewer;

        // Configuration captured before the viewer exists.
        private string _wasmUrl = "assets/wasm/xlsx_parser_bg.wasm";
        private bool? _resizable;
        private bool? _showZoomSlider;
        private double? _cellScale;
        private string _hiddenSheetMode;
        private object _initialBuffer;   // ArrayBuffer to load on mount
        private string _initialUrl;      // URL to load on mount

        private Action<int, int> _onSheetChange;
        private Action<double> _onScaleChange;
        private Action<object> _onError;
        private Action _onReady;

        /// <summary>Gets the underlying <c>XlsxViewer</c> JS instance (or <c>null</c> before mount).</summary>
        public object Viewer => _viewer;

        /// <summary>Initializes a new viewer that fills its parent.</summary>
        public XlsxViewer()
        {
            // The host IS the viewer's container: the JS viewer builds its own canvas, sheet-tab
            // bar, and scrollbars inside it. Give it a real size and relative positioning so the
            // viewer can lay out and absolutely position its chrome. Do NOT set overflow:auto —
            // the viewer manages its own scrolling.
            _host = Div(Att("tss-ooxml-xlsx-host"));
            _host.style.width = "100%";
            _host.style.height = "100%";
            _host.style.position = "relative";

            DomObserver.WhenMounted(_host, OnMounted);
            DomObserver.WhenRemoved(_host, OnRemoved);
        }

        // ── Configuration (call before the viewer is mounted) ──────────────────────

        /// <summary>Overrides the URL the parser WASM is fetched from (default <c>assets/wasm/xlsx_parser_bg.wasm</c>, resolved against the document URL).</summary>
        public XlsxViewer WithWasmUrl(string url) { _wasmUrl = url; return this; }

        /// <summary>Enables (default) or disables drag-to-resize of column widths / row heights by dragging header borders. View-only — never modifies the loaded file.</summary>
        public XlsxViewer Resizable(bool enable = true) { _resizable = enable; return this; }

        /// <summary>Shows (default) or hides the Excel-style zoom slider at the right end of the sheet-tab bar.</summary>
        public XlsxViewer ShowZoomSlider(bool show = true) { _showZoomSlider = show; return this; }

        /// <summary>Sets the scale factor for cell/header dimensions (default <c>1</c>; <c>0.5</c> = half size).</summary>
        public XlsxViewer CellScale(double scale) { _cellScale = scale; return this; }

        /// <summary>Sets how hidden / veryHidden sheets are presented: <c>"show"</c> (default), <c>"skip"</c>, or <c>"dim"</c>.</summary>
        public XlsxViewer HiddenSheetMode(string mode) { _hiddenSheetMode = mode; return this; }

        /// <summary>Loads an XLSX file (an <c>ArrayBuffer</c>) on mount (or immediately if already mounted).</summary>
        public XlsxViewer With(object arrayBuffer)
        {
            if (_viewer != null) Load(arrayBuffer);
            else { _initialBuffer = arrayBuffer; _initialUrl = null; }
            return this;
        }

        /// <summary>Loads an XLSX file from a URL on mount (or immediately if already mounted).</summary>
        public XlsxViewer WithUrl(string url)
        {
            if (_viewer != null) LoadUrl(url);
            else { _initialUrl = url; _initialBuffer = null; }
            return this;
        }

        /// <summary>Registers a callback invoked when the active sheet changes (index, total).</summary>
        public XlsxViewer OnSheetChange(Action<int, int> handler) { _onSheetChange = handler; return this; }

        /// <summary>Registers a callback invoked whenever the zoom factor changes (<c>1</c> = 100%).</summary>
        public XlsxViewer OnScaleChange(Action<double> handler) { _onScaleChange = handler; return this; }

        /// <summary>Registers a callback invoked on parse or render errors.</summary>
        public XlsxViewer OnError(Action<object> handler) { _onError = handler; return this; }

        /// <summary>Registers a callback invoked once the viewer has mounted and is ready.</summary>
        public XlsxViewer OnReady(Action handler)
        {
            _onReady = handler;
            if (_viewer != null) handler?.Invoke();
            return this;
        }

        // ── Document I/O ───────────────────────────────────────────────────────────

        /// <summary>Loads an XLSX file (an <c>ArrayBuffer</c>) into the viewer.</summary>
        public XlsxViewer Load(object arrayBuffer, Action onLoaded = null)
        {
            if (_viewer == null) { _initialBuffer = arrayBuffer; _initialUrl = null; return this; }
            Action done = () => onLoaded?.Invoke();
            Script.Write(
                "{0}.load({1}).then(function(){ {2}(); }).catch(function(e){ console.error('xlsx load failed', e); })",
                _viewer, arrayBuffer, done);
            return this;
        }

        /// <summary>Loads an XLSX file from a URL into the viewer.</summary>
        public XlsxViewer LoadUrl(string url, Action onLoaded = null)
        {
            if (_viewer == null) { _initialUrl = url; _initialBuffer = null; return this; }
            Action done = () => onLoaded?.Invoke();
            Script.Write(
                "{0}.load({1}).then(function(){ {2}(); }).catch(function(e){ console.error('xlsx load failed', e); })",
                _viewer, url, done);
            return this;
        }

        // ── Sheet navigation ─────────────────────────────────────────────────────

        /// <summary>Shows a zero-based sheet index (assumes a valid index).</summary>
        public XlsxViewer ShowSheet(int index) { if (_viewer != null) Script.Write("{0}.showSheet({1})", _viewer, index); return this; }
        /// <summary>Navigates to a sheet by zero-based index, clamped to range.</summary>
        public XlsxViewer GoToSheet(int index) { if (_viewer != null) Script.Write("{0}.goToSheet({1})", _viewer, index); return this; }
        /// <summary>Advances to the next sheet.</summary>
        public XlsxViewer NextSheet() { if (_viewer != null) Script.Write("{0}.nextSheet()", _viewer); return this; }
        /// <summary>Goes back to the previous sheet.</summary>
        public XlsxViewer PrevSheet() { if (_viewer != null) Script.Write("{0}.prevSheet()", _viewer); return this; }

        /// <summary>Total number of sheets in the loaded workbook (0 before a workbook loads).</summary>
        public int SheetCount => _viewer == null ? 0 : Script.Write<int>("{0}.sheetCount", _viewer);
        /// <summary>Current zero-based sheet index (0 before a workbook loads).</summary>
        public int SheetIndex => _viewer == null ? 0 : Script.Write<int>("{0}.sheetIndex", _viewer);
        /// <summary>Number of non-hidden sheets (the absolute <see cref="SheetCount"/> is unchanged).</summary>
        public int VisibleSheetCount => _viewer == null ? 0 : Script.Write<int>("{0}.visibleSheetCount", _viewer);
        /// <summary>The sheet names of the loaded workbook (empty before a workbook loads).</summary>
        public string[] SheetNames => _viewer == null ? new string[0] : Script.Write<string[]>("{0}.sheetNames", _viewer);

        // ── Selection ──────────────────────────────────────────────────────────────

        /// <summary>Selects a cell or range from an A1 reference (e.g. <c>"B2"</c> or <c>"A1:C4"</c>).</summary>
        public XlsxViewer Select(string a1Ref) { if (_viewer != null) Script.Write("{0}.select({1})", _viewer, a1Ref); return this; }

        /// <summary>Switches the hidden-sheet mode at runtime: <c>"show"</c>, <c>"skip"</c>, or <c>"dim"</c>.</summary>
        public XlsxViewer SetHiddenSheetMode(string mode) { if (_viewer != null) Script.Write("{0}.setHiddenSheetMode({1})", _viewer, mode); return this; }

        /// <summary>Sets the cell-selection accent color (any CSS color string; default <c>#1a73e8</c>).</summary>
        public XlsxViewer SetSelectionColor(string color) { if (_viewer != null) Script.Write("{0}.setSelectionColor({1})", _viewer, color); return this; }

        // ── Zoom (ZoomableViewer) ───────────────────────────────────────────────────

        /// <summary>Sets the absolute zoom factor (<c>1</c> = 100%), clamped to the viewer's range.</summary>
        public XlsxViewer SetScale(double scale) { if (_viewer != null) Script.Write("{0}.setScale({1})", _viewer, scale); return this; }
        /// <summary>Steps up to the next larger zoom rung.</summary>
        public XlsxViewer ZoomIn() { if (_viewer != null) Script.Write("{0}.zoomIn()", _viewer); return this; }
        /// <summary>Steps down to the next smaller zoom rung.</summary>
        public XlsxViewer ZoomOut() { if (_viewer != null) Script.Write("{0}.zoomOut()", _viewer); return this; }
        /// <summary>Fits the sheet width to the container.</summary>
        public XlsxViewer FitWidth() { if (_viewer != null) Script.Write("{0}.fitWidth()", _viewer); return this; }
        /// <summary>Fits the whole sheet to the container.</summary>
        public XlsxViewer FitPage() { if (_viewer != null) Script.Write("{0}.fitPage()", _viewer); return this; }
        /// <summary>Returns the current zoom factor (<c>1</c> = 100%).</summary>
        public double GetScale() => _viewer == null ? 1 : Script.Write<double>("{0}.getScale()", _viewer);

        // ── Find ─────────────────────────────────────────────────────────────────

        /// <summary>Clears the current find highlights.</summary>
        public XlsxViewer ClearFind() { if (_viewer != null) Script.Write("{0}.clearFind()", _viewer); return this; }

        // ── Mount / internals ──────────────────────────────────────────────────────

        private void OnMounted()
        {
            try
            {
                var opts = Script.Write<object>("{}");
                Script.Write("{0}.wasmUrl = {1}", opts, _wasmUrl);
                if (_resizable.HasValue) Script.Write("{0}.resizable = {1}", opts, _resizable.Value);
                if (_showZoomSlider.HasValue) Script.Write("{0}.showZoomSlider = {1}", opts, _showZoomSlider.Value);
                if (_cellScale.HasValue) Script.Write("{0}.cellScale = {1}", opts, _cellScale.Value);
                if (!string.IsNullOrEmpty(_hiddenSheetMode)) Script.Write("{0}.hiddenSheetMode = {1}", opts, _hiddenSheetMode);

                if (_onSheetChange != null)
                {
                    Action<int, int> onSheet = (i, t) => { _onSheetChange?.Invoke(i, t); };
                    Script.Write("{0}.onSheetChange = function(i, t){ {1}(i, t); }", opts, onSheet);
                }
                if (_onScaleChange != null)
                {
                    Action<double> onScale = s => { _onScaleChange?.Invoke(s); };
                    Script.Write("{0}.onScaleChange = function(s){ {1}(s); }", opts, onScale);
                }
                if (_onError != null)
                {
                    Action<object> onErr = e => { _onError?.Invoke(e); };
                    Script.Write("{0}.onError = function(e){ {1}(e); }", opts, onErr);
                }

                _viewer = Script.Write<object>("new globalThis.ooxmlxlsx.XlsxViewer({0}, {1})", _host, opts);

                if (_initialBuffer != null) Load(_initialBuffer);
                else if (!string.IsNullOrEmpty(_initialUrl)) LoadUrl(_initialUrl);

                _onReady?.Invoke();
            }
            catch (Exception e)
            {
                System.Console.WriteLine("Failed to initialize XlsxViewer: " + e.Message);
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
