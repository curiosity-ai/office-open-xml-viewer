using System;
using System.Threading.Tasks;
using Transpose;
using static Transpose.Core.dom;

namespace Tesserae.Ooxml.Xlsx
{
    /// <summary>
    /// Headless wrapper around the @silurus/ooxml <c>XlsxWorkbook</c> engine — parse an XLSX and
    /// inspect its sheets programmatically, so you can compose your own UI (sheet pickers, custom
    /// grids, master-detail panes) instead of using the full <see cref="XlsxViewer"/> component.
    /// </summary>
    [Transpose.Name("ooxml.XlsxWorkbook")]
    public sealed class XlsxWorkbook
    {
        // The live JS `XlsxWorkbook` engine instance.
        private object _wb;

        private XlsxWorkbook(object wb) => _wb = wb;

        /// <summary>Gets the underlying JS <c>XlsxWorkbook</c> instance.</summary>
        public object Engine => _wb;

        /// <summary>
        /// Loads an XLSX file (an <c>ArrayBuffer</c> or URL string) into a headless workbook engine.
        /// </summary>
        public static Task<XlsxWorkbook> LoadAsync(object source, string wasmUrl = "assets/wasm/xlsx_parser_bg.wasm")
        {
            var tcs = new TaskCompletionSource<XlsxWorkbook>();
            var opts = Script.Write<object>("{}");
            Script.Write("{0}.wasmUrl = {1}", opts, wasmUrl);
            var promise = Script.Write<object>("globalThis.ooxmlxlsx.XlsxWorkbook.load({0}, {1})", source, opts);
            Action<object> res = wb => tcs.SetResult(new XlsxWorkbook(wb));
            Action<object> rej = err => tcs.SetException(new Exception("xlsx load failed: " + Script.Write<string>("String({0})", err)));
            Script.Write("{0}.then(function(w){ {1}(w); }, function(e){ {2}(e); })", promise, res, rej);
            return tcs.Task;
        }

        /// <summary>Total number of sheets in the workbook.</summary>
        public int SheetCount => _wb == null ? 0 : Script.Write<int>("{0}.sheetCount", _wb);

        /// <summary>The sheet names of the workbook.</summary>
        public string[] SheetNames => _wb == null ? new string[0] : Script.Write<string[]>("{0}.sheetNames", _wb);

        /// <summary>Releases the underlying engine (and its Web Worker).</summary>
        public void Destroy()
        {
            if (_wb != null)
            {
                try { Script.Write("{0}.destroy()", _wb); } catch { }
                _wb = null;
            }
        }
    }
}
