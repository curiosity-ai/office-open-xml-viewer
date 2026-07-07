using System.Threading.Tasks;

namespace Tesserae.Ooxml.Docx
{
    /// <summary>
    /// Static entry point / factory for Tesserae.Ooxml.Docx, mirroring Tesserae's <c>UI</c> class.
    /// Use <see cref="Viewer()"/> for the visual, Canvas-based DOCX viewer component, or the
    /// document helpers for the headless (programmatic) engine.
    /// </summary>
    public static class DOCX
    {
        /// <summary>Creates a new <see cref="DocxViewer"/> component (renders into its own canvas).</summary>
        public static DocxViewer Viewer() => new DocxViewer();

        /// <summary>Creates a <see cref="DocxViewer"/> component and loads a DOCX file (an <c>ArrayBuffer</c>) on mount.</summary>
        public static DocxViewer Viewer(object arrayBuffer) => new DocxViewer().With(arrayBuffer);

        /// <summary>Creates a <see cref="DocxViewer"/> component and loads a DOCX file from a URL on mount.</summary>
        public static DocxViewer Viewer(string url) => new DocxViewer().WithUrl(url);

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c> or URL string) into a headless document engine.</summary>
        public static Task<DocxDocument> LoadAsync(object source) => DocxDocument.LoadAsync(source);
    }
}
