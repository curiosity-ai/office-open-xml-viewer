using System;
using System.Threading.Tasks;
using Transpose;
using static Transpose.Core.dom;

namespace Tesserae.Ooxml.Pptx
{
    /// <summary>
    /// Headless wrapper around the @silurus/ooxml <c>PptxPresentation</c> engine — parse a PPTX and
    /// render its slides into any caller-supplied <c>&lt;canvas&gt;</c>, so you can compose your own UI
    /// (thumbnail grids, scroll views, master-detail panes) instead of using <see cref="PptxViewer"/>.
    /// </summary>
    [Transpose.Name("ooxml.PptxPresentation")]
    public sealed class PptxPresentation
    {
        // The live JS `PptxPresentation` engine instance.
        private object _pres;

        private PptxPresentation(object pres) => _pres = pres;

        /// <summary>Gets the underlying JS <c>PptxPresentation</c> instance.</summary>
        public object Engine => _pres;

        /// <summary>
        /// Loads a PPTX file (an <c>ArrayBuffer</c> or URL string) into a headless presentation engine.
        /// </summary>
        public static Task<PptxPresentation> LoadAsync(object source, string wasmUrl = "assets/wasm/pptx_parser_bg.wasm")
        {
            var tcs = new TaskCompletionSource<PptxPresentation>();
            var opts = Script.Write<object>("{}");
            Script.Write("{0}.wasmUrl = {1}", opts, wasmUrl);
            var promise = Script.Write<object>("globalThis.ooxmlpptx.PptxPresentation.load({0}, {1})", source, opts);
            Action<object> res = pres => tcs.SetResult(new PptxPresentation(pres));
            Action<object> rej = err => tcs.SetException(new Exception("pptx load failed: " + Script.Write<string>("String({0})", err)));
            Script.Write("{0}.then(function(p){ {1}(p); }, function(e){ {2}(e); })", promise, res, rej);
            return tcs.Task;
        }

        /// <summary>Total slide count.</summary>
        public int SlideCount => _pres == null ? 0 : Script.Write<int>("{0}.slideCount", _pres);

        /// <summary>Speaker-notes text for a zero-based slide index (empty when the slide has no notes).</summary>
        public string GetNotes(int index) => _pres == null ? null : Script.Write<string>("{0}.getNotes({1})", _pres, index);

        /// <summary>Renders a zero-based slide index into the given canvas.</summary>
        public Task RenderSlide(HTMLCanvasElement canvas, int index)
        {
            var tcs = new TaskCompletionSource<object>();
            if (_pres == null) { tcs.SetResult(null); return tcs.Task; }
            var promise = Script.Write<object>("{0}.renderSlide({1}, {2})", _pres, canvas, index);
            Action ok = () => tcs.SetResult(null);
            Action<object> rej = e => tcs.SetException(new Exception("pptx renderSlide failed"));
            Script.Write("Promise.resolve({0}).then(function(){ {1}(); }, function(e){ {2}(e); })", promise, ok, rej);
            return tcs.Task;
        }

        /// <summary>Releases the underlying engine (and its Web Worker).</summary>
        public void Destroy()
        {
            if (_pres != null)
            {
                try { Script.Write("{0}.destroy()", _pres); } catch { }
                _pres = null;
            }
        }
    }
}
