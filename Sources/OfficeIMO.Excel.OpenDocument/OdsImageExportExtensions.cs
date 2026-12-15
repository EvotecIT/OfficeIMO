using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

/// <summary>Thin ODS image-export bridge over the Excel visual renderer.</summary>
public static partial class OdsImageExportExtensions {
    // Converts the source to Excel semantics and streams the selected ODS worksheets with the conversion findings attached.
    private static void ExportEach(OdsDocument source, OfficeImageExportFormat format, ExcelImageExportOptions effective,
        OdsExcelExportOptions? conversionOptions, OfficeImageExportConsumer consumer, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OdfConversionResult<ExcelDocument> conversion = source.ConvertToExcelWithEvidence(conversionOptions);
        using (conversion.Value) {
            conversion.Value.StreamImages(format, result => consumer(effective.EnsureAccepted(OdfImageExportDiagnostics.Attach(result, conversion.Report))), effective, cancellationToken);
        }
    }
}
