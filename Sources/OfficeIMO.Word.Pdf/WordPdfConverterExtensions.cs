using OfficeIMO.Core.Internal;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    /// <summary>
    /// Provides extension methods for converting <see cref="WordDocument"/> instances to PDF files.
    /// </summary>
    public static partial class WordPdfConverterExtensions {


        /// <summary>
        /// Converts the specified <see cref="WordDocument"/> to a PDF document and returns conversion diagnostics with it.
        /// </summary>
        internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this WordDocument document, WordPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(document);
            return ConvertEffective(document, WordPdfExportOptions.CreateEffective(options), cancellationToken);
        }

        /// <summary>Converts with options already copied and validated by <see cref="WordPdfExportOptions.CreateEffective"/>.</summary>
        private static PdfCore.PdfDocumentConversionResult ConvertEffective(WordDocument document, WordPdfExportOptions operation, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(document);
            return OfficeInvalidFile.Convert(OfficeLimitOwners.Word,
                () => RunWithNativeTableStack(DeepestNativeTable(document), () => ConvertEffectiveCore(document, operation, cancellationToken)));
        }

        private static PdfCore.PdfDocumentConversionResult ConvertEffectiveCore(WordDocument document, WordPdfExportOptions operation, CancellationToken cancellationToken) {
            operation.CancellationToken = cancellationToken;
            operation.CancellationToken.ThrowIfCancellationRequested();
            EnsureNativeParagraphBudget(document, operation);
            // Rendering reads a snapshot so callers keep their editable Word story handles and field results.
            WordDocument snapshot = document.CreateWritableSnapshot();
            operation.ConversionSource = document;
            snapshot.FilePath = document.FilePath;
            document = snapshot;
            try {
                if (operation.DateTimeFields == WordDateTimeFieldMode.Refresh) {
                    snapshot.UpdateFields(new WordFieldUpdateOptions { CurrentDateTime = operation.CurrentDateTime, DateTimeFieldsOnly = true });
                    operation.CancellationToken.ThrowIfCancellationRequested();
                }
                ApplyNativeTemplateStyles(snapshot);
                PdfCore.PdfDocument pdf;
                // The revision view decides which paragraphs Word projects and which fields are there, so it opens before any story is read.
                using IDisposable trackedChangeScope = UseNativeTrackedChangeView(operation.Markup);
                RefreshNativeBoundText(snapshot, cancellationToken);
                NormalizeNativeLiteralText(snapshot, cancellationToken);
                IReadOnlyList<NativePageReference> pageReferences = operation.KeepCachedFieldResults ? Array.Empty<NativePageReference>()
                    : RefreshNativeFields(snapshot, operation, cancellationToken);
                using IDisposable reviewMarkupScope = UseNativeReviewMarkup(document, operation);
                using IDisposable runPaintScope = WordRunFormatting.BeginConversionScope(cancellationToken);
                using IDisposable storyScope = WordHeaderFooterResolutionSnapshot.Begin(document, cancellationToken);
                // Rendering reads each section's content many times; the body is split into sections once.
                using IDisposable bodySections = document.UseBodySectionSnapshot();
                using IDisposable styleReferences = UseNativeStyleReferences(NativeStyleReferences.Read(document, pageReferences, cancellationToken));
                using IDisposable contentControlNames = UseNativeContentControlNameIndex(operation.PdfOptions);
                ReportNativeTrackedChanges(document, operation);
                ReportNativeContentFidelity(document, operation);
                using (WordComplexFieldRunVisibility.BeginConversionScope())
                    pdf = CreateOfficeIMOPdfDocument(document, operation);
                operation.CancellationToken.ThrowIfCancellationRequested();
                if (snapshot != null) pdf.RetainConversionInput(snapshot);
                return new PdfCore.PdfDocumentConversionResult(pdf, operation.Report);
            } catch {
                snapshot?.Dispose();
                throw;
            }
        }





















        /// <summary>Refuses a main story with more paragraphs than the export limit before any layout work or snapshot.</summary>
        private static void EnsureNativeParagraphBudget(WordDocument document, WordPdfExportOptions options) {
            int limit = options.MaxParagraphs;
            long count = 0;
            foreach (OfficeXmlNode _ in document.DocumentNode().Descendants(WordXml.W, "p")) {
                if (++count > limit) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Word, "MaxParagraphs", limit, message: "The main document has more than " +
                        limit.ToString("N0", System.Globalization.CultureInfo.InvariantCulture) +
                        " paragraphs, the PDF export limit set by WordPdfExportOptions.MaxParagraphs.");
                }
                if ((count & 0xFFFF) == 0) options.CancellationToken.ThrowIfCancellationRequested();
            }
        }

        private static string ValidateOutputPath(string path, string paramName) {
            string fullPath;
            try {
                fullPath = Path.GetFullPath(path);
            } catch (Exception ex) {
                throw new ArgumentException("Path is invalid.", paramName, ex);
            }

            if (Directory.Exists(fullPath) && (File.GetAttributes(fullPath) & FileAttributes.Directory) == FileAttributes.Directory) {
                throw new ArgumentException("Path refers to a directory; a file path is required.", paramName);
            }

            string fileName = Path.GetFileName(fullPath);
            if (string.IsNullOrEmpty(fileName)) {
                throw new ArgumentException("Path must include a file name.", paramName);
            }

            if (fileName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0) {
                throw new ArgumentException("Path contains invalid file name characters.", paramName);
            }

            return fullPath;
        }
    }
}
