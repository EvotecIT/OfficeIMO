using OfficeIMO.Excel.Legacy;
using OfficeIMO.Legacy;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    // Lotus 1-2-3, Quattro Pro, Multiplan, Microsoft Works, SYLK and DIF sources. The workbook is a new projection, so it
    // is not associated with the source file: saving needs an explicit destination and never replaces the original.
    private static ExcelDocument? TryLoadLegacySpreadsheet(byte[] bytes, ExcelLoadOptions options, string? filePath) {
        if (!options.AllowBinaryProjection || !options.ImportsLegacySpreadsheetFormats
            || !ExcelDocumentLoadRouting.MayBeLegacySpreadsheet(bytes)) return null;
        CancellationToken cancellationToken = options.LoadCancellationToken;
        SpreadsheetImportOptions settings = options.LegacyImport.Clone();
        bool legacyLimitApplies = options.MaxLegacyInputBytes < settings.MaxInputBytes;
        if (legacyLimitApplies) settings.MaxInputBytes = options.MaxLegacyInputBytes;
        SpreadsheetImportResult? imported;
        try {
            imported = SpreadsheetImporter.TryImport(bytes, settings, filePath, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (legacyLimitApplies && exception.LimitName == nameof(settings.MaxInputBytes)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(options.MaxLegacyInputBytes), exception.Limit, exception.Actual,
                exception.Message, exception);
        }
        if (imported == null) return null;
        bool readOnly = options.AccessMode == OfficeDocumentAccessMode.ReadOnly;
        ExcelDocument document = imported.Value;
        try {
            if (!readOnly && options.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose) {
                throw new NotSupportedException("SaveOnDispose is not supported for imported legacy spreadsheets. Use an explicit Save operation.");
            }
            LegacyImportSecurity.Validate(imported.Report, options.PackageSecurity, "legacy spreadsheet");
            if (readOnly) document = ReopenProjectedWorkbookReadOnly(document);
            cancellationToken.ThrowIfCancellationRequested();
            document._sourceLoadDiagnostics = CreateLegacySpreadsheetDiagnostics(imported).ToArray();
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }

    private static IEnumerable<OfficeDiagnostic> CreateLegacySpreadsheetDiagnostics(SpreadsheetImportResult imported) {
        yield return new OfficeDiagnostic("legacy-spreadsheet-imported", OfficeDiagnosticSeverity.Information,
            $"Imported a {imported.Detection.Format} spreadsheet ({imported.Detection.ProfileId}) with {imported.Report.Quality} quality.",
            imported.Detection.ProfileId, "Excel");
        foreach (OfficeDiagnostic diagnostic in imported.Report.Diagnostics) yield return diagnostic;
    }
}
