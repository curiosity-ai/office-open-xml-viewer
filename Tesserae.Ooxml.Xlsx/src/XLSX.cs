using System.Threading.Tasks;

namespace Tesserae.Ooxml.Xlsx
{
    /// <summary>
    /// Static entry point / factory for Tesserae.Ooxml.Xlsx, mirroring Tesserae's <c>UI</c> class.
    /// Use <see cref="Viewer()"/> for the visual, container-based XLSX viewer component (it builds
    /// its own canvas + sheet-tab bar + scrollbars), or the workbook helpers for the headless
    /// (programmatic) engine.
    /// </summary>
    public static class XLSX
    {
        /// <summary>Creates a new <see cref="XlsxViewer"/> component (builds its own canvas + tab bar inside its host).</summary>
        public static XlsxViewer Viewer() => new XlsxViewer();

        /// <summary>Creates a <see cref="XlsxViewer"/> component and loads an XLSX file (an <c>ArrayBuffer</c>) on mount.</summary>
        public static XlsxViewer Viewer(object arrayBuffer) => new XlsxViewer().With(arrayBuffer);

        /// <summary>Creates a <see cref="XlsxViewer"/> component and loads an XLSX file from a URL on mount.</summary>
        public static XlsxViewer Viewer(string url) => new XlsxViewer().WithUrl(url);

        /// <summary>Loads an XLSX file (an <c>ArrayBuffer</c> or URL string) into a headless workbook engine.</summary>
        public static Task<XlsxWorkbook> LoadAsync(object source) => XlsxWorkbook.LoadAsync(source);
    }
}
