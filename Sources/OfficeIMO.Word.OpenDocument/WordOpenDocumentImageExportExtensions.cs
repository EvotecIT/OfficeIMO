using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;

namespace OfficeIMO.Word.OpenDocument;

/// <summary>Thin ODT image-export bridge over the Word visual renderer.</summary>
public static partial class WordOpenDocumentImageExportExtensions {
    // Converts the ODT document to Word semantics and renders the selected pages with the conversion findings attached.
    private static OfficeImageExportResult Export(OdtDocument source, OfficeImageExportFormat format, WordImageExportOptions effective,
        WordOpenDocumentConversionOptions? conversionOptions, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence(conversionOptions);
        using (conversion.Value) {
            OfficeImageExportResult image = WordPageImageExport.Render(conversion.Value, format, effective, cancellationToken);
            return effective.EnsureAccepted(OdfImageExportDiagnostics.Attach(image, conversion.Report));
        }
    }

    private static void ExportEach(OdtDocument source, OfficeImageExportFormat format, WordImageExportOptions effective,
        WordOpenDocumentConversionOptions? conversionOptions, OfficeImageExportConsumer consumer, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence(conversionOptions);
        using (conversion.Value) {
            WordPageImageExport.RenderPages(conversion.Value, format, effective,
                result => consumer(effective.EnsureAccepted(OdfImageExportDiagnostics.Attach(result, conversion.Report))),
                cancellationToken);
        }
    }
}
