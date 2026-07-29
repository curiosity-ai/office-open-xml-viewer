using System;
using System.Threading.Tasks;
using Transpose;
using static Transpose.Core.dom;

namespace Tesserae.Ooxml.Docx
{
    /// <summary>
    /// Headless wrapper around the @silurus/ooxml <c>DocxDocument</c> engine — parse a DOCX and
    /// render its pages into any caller-supplied <c>&lt;canvas&gt;</c>, so you can compose your own UI
    /// (thumbnail grids, scroll views, master-detail panes) instead of using <see cref="DocxViewer"/>.
    /// </summary>
    [Transpose.Name("ooxml.DocxDocument")]
    public sealed class DocxDocument
    {
        // The live JS `DocxDocument` engine instance.
        private object _doc;

        private DocxDocument(object doc) => _doc = doc;

        /// <summary>Gets the underlying JS <c>DocxDocument</c> instance.</summary>
        public object Engine => _doc;

        /// <summary>
        /// Loads a DOCX file (an <c>ArrayBuffer</c> or URL string) into a headless document engine.
        /// </summary>
        public static Task<DocxDocument> LoadAsync(object source, string wasmUrl = "assets/wasm/docx_parser_bg.wasm")
        {
            var tcs = new TaskCompletionSource<DocxDocument>();
            var opts = Script.Write<object>("{}");
            Script.Write("{0}.wasmUrl = {1}", opts, wasmUrl);
            var promise = Script.Write<object>("globalThis.ooxmldocx.DocxDocument.load({0}, {1})", source, opts);
            Action<object> res = doc => tcs.SetResult(new DocxDocument(doc));
            Action<object> rej = err => tcs.SetException(new Exception("docx load failed: " + Script.Write<string>("String({0})", err)));
            Script.Write("{0}.then(function(d){ {1}(d); }, function(e){ {2}(e); })", promise, res, rej);
            return tcs.Task;
        }

        /// <summary>Total page count.</summary>
        public int PageCount => _doc == null ? 0 : Script.Write<int>("{0}.pageCount", _doc);

        /// <summary>Renders a zero-based page index into the given canvas.</summary>
        public Task RenderPage(HTMLCanvasElement canvas, int index)
        {
            var tcs = new TaskCompletionSource<object>();
            if (_doc == null) { tcs.SetResult(null); return tcs.Task; }
            var promise = Script.Write<object>("{0}.renderPage({1}, {2})", _doc, canvas, index);
            Action ok = () => tcs.SetResult(null);
            Action<object> rej = e => tcs.SetException(new Exception("docx renderPage failed"));
            Script.Write("Promise.resolve({0}).then(function(){ {1}(); }, function(e){ {2}(e); })", promise, ok, rej);
            return tcs.Task;
        }

        /// <summary>Releases the underlying engine (and its Web Worker).</summary>
        public void Destroy()
        {
            if (_doc != null)
            {
                try { Script.Write("{0}.destroy()", _doc); } catch { }
                _doc = null;
            }
        }
    }
}
