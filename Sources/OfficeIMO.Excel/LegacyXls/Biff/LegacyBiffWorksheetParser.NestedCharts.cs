using OfficeIMO.Excel.LegacyXls.Diagnostics;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff;

internal static partial class LegacyBiffWorksheetParser {
    private const ushort ChartBofSubstreamType = 0x0020;

    private static void ReportUnprojectedEmbeddedChart(byte[] bof, string sheetName, int offset,
        List<LegacyXlsUnsupportedFeature> unsupported, List<LegacyXlsImportDiagnostic> diagnostics,
        LegacyXlsImportOptions options) {
        if (bof.Length < 4 || BiffRecordReader.ReadUInt16(bof, 2) != ChartBofSubstreamType) return;

        // Reading the nested chart metadata does not create an editable worksheet chart.
        var feature = new LegacyXlsUnsupportedFeature(LegacyXlsUnsupportedFeatureKind.Chart,
            "xls-biff-feature-embedded-chart-unprojected",
            "The embedded chart is omitted when the worksheet is projected to Open XML.",
            sheetName, offset, (ushort)BiffRecordType.Bof, "Chart:Embedded");
        unsupported.Add(feature);
        if (options.ReportUnsupportedContent) {
            diagnostics.Add(new LegacyXlsImportDiagnostic(LegacyXlsDiagnosticSeverity.Warning,
                feature.Code, feature.Description, sheetName: sheetName, recordOffset: offset,
                recordType: feature.RecordType, detailCode: feature.DetailCode));
        }
    }

    // An embedded chart has its own data cache and metadata. Its NUMBER, BOOLERR,
    // DIMENSIONS and view records must never enter the enclosing worksheet model.
    private static void ReadNestedChartRecord(BiffRecord record, string sheetName, BiffChartMetadataReaderState state,
        IReadOnlyList<BiffExternSheetReference> externSheets, IReadOnlyList<LegacyXlsExternalReference> externalReferences,
        IReadOnlyList<string> sheetNames, IReadOnlyList<string?> names, List<LegacyXlsChartRecord> charts,
        List<LegacyXlsDrawingRecord> drawings, List<LegacyXlsFormulaTokenRecord> tokens,
        List<LegacyXlsUnsupportedFeature> unsupported, List<LegacyXlsPreservedFeatureRecord> preserved,
        List<LegacyXlsImportDiagnostic> diagnostics, LegacyXlsImportOptions options, LegacyXlsDecodedImageBudget? budget) {
        if (record.Type == (ushort)BiffRecordType.Bof) return;
        if (BiffChartMetadataReader.TryRead(record, sheetName, charts, state, externSheets, externalReferences, sheetNames, names, budget)) {
            BiffChartMetadataReader.ScanFormulaTokens(record, sheetName, tokens);
            if (!charts[charts.Count - 1].HasSupportedChartMetadata)
                AddUnsupportedFeature(unsupported, preserved, diagnostics, options, record.Type, record.Offset, sheetName, record.Payload.Length);
        } else if (BiffDrawingMetadataReader.TryRead(record, sheetName, drawings, budget)) {
            if (!drawings[drawings.Count - 1].HasSupportedDrawingMetadata)
                AddUnsupportedFeature(unsupported, preserved, diagnostics, options, record.Type, record.Offset, sheetName, record.Payload.Length);
        } else if (BiffUnsupportedRecordDiagnostics.IsPreserveOnlyFeatureRecord(record.Type)) {
            AddUnsupportedFeature(unsupported, preserved, diagnostics, options, record.Type, record.Offset, sheetName, record.Payload.Length);
        }
    }
}
