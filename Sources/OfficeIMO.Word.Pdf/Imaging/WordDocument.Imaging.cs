using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word {
    /// <summary>Renders Word pages through the PDF layout adapter.</summary>
    public static partial class WordImageExportExtensions {
        /// <summary>
        /// Creates a format-neutral visual snapshot for the first page, or for the one page <see cref="OfficeImageExportOptions.PageSelector"/> selects.
        /// </summary>
        public static WordDocumentVisualInfo CreateVisualSnapshot(this WordDocument document, WordImageExportOptions? options = null) {
            WordImageExportOptions resolved = NormalizeImageExportOptions(options);
            return WordPageImageExport.CreateSnapshot(document, resolved);
        }

        /// <summary>Returns the shared layout's document page count.</summary>
        public static int GetEstimatedPageCount(this WordDocument document) =>
            WordPageImageExport.EstimatePageCount(document, new OfficeIMO.Word.Pdf.WordPdfExportOptions());

        /// <summary>
        /// Returns how many pages PDF export with <paramref name="layoutOptions"/> produces, using the same fonts,
        /// substitutions and resource policy.
        /// </summary>
        /// <param name="document">Document to lay out; it is not changed.</param>
        /// <param name="layoutOptions">PDF export options whose layout is counted.</param>
        public static int GetEstimatedPageCount(this WordDocument document, OfficeIMO.Word.Pdf.WordPdfExportOptions layoutOptions) {
            ArgumentNullException.ThrowIfNull(layoutOptions);
            return WordPageImageExport.EstimatePageCount(document, layoutOptions.Clone());
        }

        /// <summary>
        /// Creates format-neutral visual snapshots for the pages <see cref="OfficeImageExportOptions.PageSelector"/> selects,
        /// or for every page, with cooperative cancellation during pagination.
        /// </summary>
        public static IReadOnlyList<WordDocumentVisualInfo> CreateVisualSnapshots(this WordDocument document,
            WordImageExportOptions? options = null, CancellationToken cancellationToken = default) {
            WordImageExportOptions resolved = NormalizeImageExportOptions(options);
            return WordPageImageExport.CreateSnapshots(document, resolved, cancellationToken);
        }

        /// <summary>
        /// Returns how many pages image export with <paramref name="options"/> produces, including its layout options and fonts.
        /// </summary>
        /// <remarks>Page selection settings do not change the count.</remarks>
        public static int GetEstimatedImagePageCount(this WordDocument document, WordImageExportOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            return WordPageImageExport.EstimatePageCount(document, NormalizeImageExportOptions(options));
        }

        private static WordImageExportOptions NormalizeImageExportOptions(WordImageExportOptions? options) {
            return (options ?? new WordImageExportOptions()).CreateEffectiveImageExportOptions<WordImageExportOptions>();
        }
    }
}
