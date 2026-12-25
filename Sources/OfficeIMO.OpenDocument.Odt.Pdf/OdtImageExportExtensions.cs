using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;

using OfficeIMO.Word.OpenDocument;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO.OpenDocument.Odt.Pdf;

/// <summary>Renders ODT pages as images through the Word page renderer.</summary>
public static partial class OdtImageExportExtensions {
    // Converts the ODT document to Word semantics and renders the selected pages with the conversion findings attached.
    private static OfficeImageExportResult Export(OdtDocument source, OfficeImageExportFormat format, WordImageExportOptions effective,
        OdtWordExportOptions? conversionOptions, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence(conversionOptions, forRendering: true);
        using (conversion.Value) {
            OfficeImageExportResult image = WordPageImageExport.Render(conversion.Value, format, effective, cancellationToken);
            return effective.EnsureAccepted(OdfImageExportDiagnostics.Attach(image, conversion.Report));
        }
    }

    private static void ExportEach(OdtDocument source, OfficeImageExportFormat format, WordImageExportOptions effective,
        OdtWordExportOptions? conversionOptions, OfficeImageExportConsumer consumer, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<WordDocument> conversion = source.ConvertToWordWithEvidence(conversionOptions, forRendering: true);
        using (conversion.Value) {
            WordPageImageExport.RenderPages(conversion.Value, format, effective,
                result => consumer(effective.EnsureAccepted(OdfImageExportDiagnostics.Attach(result, conversion.Report))),
                cancellationToken);
        }
    }
}
