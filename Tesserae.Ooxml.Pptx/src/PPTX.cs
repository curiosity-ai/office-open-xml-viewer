using System.Threading.Tasks;

namespace Tesserae.Ooxml.Pptx
{
    /// <summary>
    /// Static entry point / factory for Tesserae.Ooxml.Pptx, mirroring Tesserae's <c>UI</c> class.
    /// Use <see cref="Viewer()"/> for the visual, Canvas-based PPTX viewer component, or the
    /// presentation helpers for the headless (programmatic) engine.
    /// </summary>
    public static class PPTX
    {
        /// <summary>Creates a new <see cref="PptxViewer"/> component (renders into its own canvas).</summary>
        public static PptxViewer Viewer() => new PptxViewer();

        /// <summary>Creates a <see cref="PptxViewer"/> component and loads a PPTX file (an <c>ArrayBuffer</c>) on mount.</summary>
        public static PptxViewer Viewer(object arrayBuffer) => new PptxViewer().With(arrayBuffer);

        /// <summary>Creates a <see cref="PptxViewer"/> component and loads a PPTX file from a URL on mount.</summary>
        public static PptxViewer Viewer(string url) => new PptxViewer().WithUrl(url);

        /// <summary>Loads a PPTX file (an <c>ArrayBuffer</c> or URL string) into a headless presentation engine.</summary>
        public static Task<PptxPresentation> LoadAsync(object source) => PptxPresentation.LoadAsync(source);
    }
}
