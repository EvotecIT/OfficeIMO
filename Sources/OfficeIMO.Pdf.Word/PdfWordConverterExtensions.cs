using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    /// <summary>
    /// Converts PDF documents and logical content into Word documents.
    /// PDF parsing, stream handling, and page selection remain owned by <c>OfficeIMO.Pdf</c>.
    /// </summary>
    public static partial class PdfWordConverterExtensions {
        /// <summary>Converts an opened PDF into a Word document using the selected import mode with conversion diagnostics.</summary>
        internal static PdfWordConversionResult ConvertToWordWithEvidence(
            this PdfCore.PdfDocument document,
            PdfWordExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(document);
            PdfWordExportOptions operation = PdfWordExportOptions.CreateEffective(options);
            operation.CancellationToken = cancellationToken;
            // The page limit applies before any page is read or rendered, to the pages the read selects: the conversion's
            // own selection, or else the one the document was opened with.
            int pageCount = document.Inspect(cancellationToken).PageCount;
            int selectedPageCount = operation.ReadOptions.PageSelector?.Resolve(pageCount).Count ?? pageCount;
            cancellationToken.ThrowIfCancellationRequested();
            EnsureWithinPageLimit(selectedPageCount, operation);
            if (operation.Mode == WordPdfImportMode.VisualPages) return PdfWordConverter.ConvertVisualPages(document, operation);

            PdfCore.PdfDocumentReadResult logical = document.Read(operation.ReadOptions, cancellationToken);
            EnsureWithinPageLimit(logical.Pages.Count, operation);
            WordDocument word = PdfWordConverter.Convert(logical, operation);
            return new PdfWordConversionResult(word, operation.Report);
        }

        /// <summary>Converts a logical PDF model into an editable Word document with conversion diagnostics.</summary>
        internal static PdfWordConversionResult ConvertToWordWithEvidence(
            this PdfCore.PdfDocumentReadResult document,
            PdfWordExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(document);

            PdfWordExportOptions operation = PdfWordExportOptions.CreateEffective(options);
            if (operation.Mode != WordPdfImportMode.EditableContent)
                throw new NotSupportedException("Visual page conversion requires an opened PDF document, not a reduced logical model.");
            EnsureWithinPageLimit(document.Pages.Count, operation);
            operation.CancellationToken = cancellationToken;
            WordDocument word = PdfWordConverter.Convert(document, operation);
            return new PdfWordConversionResult(word, operation.Report);
        }

        private static void EnsureWithinPageLimit(int pageCount, PdfWordExportOptions options) {
            if (pageCount > options.MaxPages) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxPages", options.MaxPages, message: $"PDF import page count {pageCount} exceeded the configured limit of {options.MaxPages}.");
            }
        }
    }
}
