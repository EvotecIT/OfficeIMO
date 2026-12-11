using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.OpenDocument;

/// <summary>Thin ODP image-export bridge over the PowerPoint visual renderer.</summary>
public static partial class PowerPointOpenDocumentImageExportExtensions {
    // Converts the source to PowerPoint semantics and streams the selected ODP slides with the conversion findings attached.
    private static void ExportEach(OdpPresentation source, OfficeImageExportFormat format, PowerPointImageExportOptions effective,
        PowerPointOpenDocumentConversionOptions? conversionOptions, OfficeImageExportConsumer consumer, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<PowerPointDocument> conversion = source.ConvertToPowerPointWithEvidence(conversionOptions);
        using (conversion.Value) {
            PowerPointPageImageExport.RenderPages(conversion.Value, format, effective, result => consumer(effective.EnsureAccepted(OdfImageExportDiagnostics.Attach(result, conversion.Report))), cancellationToken);
        }
    }
}
