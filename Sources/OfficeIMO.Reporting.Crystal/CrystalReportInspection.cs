using System.Collections.ObjectModel;

namespace OfficeIMO.Reporting.Crystal;

internal enum CrystalReportFeature {
    DatabaseField,
    Parameter,
    FormulaSlot,
    Group,
    Summary,
    RunningTotal,
    Section,
    FieldObject,
    TextObject,
    LineObject,
    BoxObject,
    PictureObject,
    SubreportObject,
    CrossTabObject,
    PrinterSettings,
    ChartObject,
    SqlExpressionDeclaration
}

/// <summary>Distinct source and decoded-definition identities, authored features, and compilation results.</summary>
/// <remarks>Feature counts include hidden objects and system formula slots. Charts and cross-tabs are counted as individual objects.</remarks>
internal sealed record CrystalReportInspection(string SourceSha256, string DefinitionSha256,
    IReadOnlyDictionary<CrystalReportFeature, int> Features) {
    internal string? Fingerprint { get; init; }
    internal ReportDefinition? Definition { get; init; }
    internal int? DeclaredSavedRows { get; init; }
    internal bool? RecordSelectionUsesParameters { get; init; }
    internal bool? CommandUsesParameters { get; init; }
    internal ReportException? DataDiagnostic { get; init; }
    internal ReportException? SavedDataDiagnostic { get; init; }
    internal ReportException? PrintDiagnostic => Definition?.PrintDiagnostic;

    internal static IReadOnlyDictionary<CrystalReportFeature, int> ReadFeatures(byte[] data, CancellationToken cancellationToken) {
        var features = new Dictionary<CrystalReportFeature, int>();
        var records = new CrystalRecordReader(data);
        while (records.Remaining != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if ((schema, tag) == (0x0700, CrystalCrossTabRecords.OpeningTag)) {
                record.ReadRecord(CrystalCrossTabRecords.HeaderTag, 0x0700);
                CrystalCrossTabRecords.ReadBody(records, cancellationToken);
            } else if ((schema, tag) == (0x0700, CrystalCrossTabRecords.ClosingTag)) {
                throw new InvalidDataException("A Crystal cross-tab ends without an opening record.");
            } else if ((schema, tag) == (0x0700, CrystalChartRecords.OpeningTag)) {
                CrystalChartRecords.Skip(records, cancellationToken);
            } else if ((schema, tag) == (0x0700, CrystalChartRecords.ClosingTag)) {
                throw new InvalidDataException("A Crystal chart ends without an opening record.");
            }

            CrystalReportFeature? feature = (schema, tag) switch {
                (0x0700, 0x0003 or 0x0005) => CrystalReportFeature.PrinterSettings,
                (0x0700, 0x0073) => CrystalReportFeature.DatabaseField,
                (0x0701, 0x007a) => CrystalReportFeature.Parameter,
                (0x0700, 0x0077) => CrystalReportFeature.FormulaSlot,
                (0x0700, 0x00e5) => CrystalReportFeature.Group,
                (0x0700, 0x007f) => CrystalReportFeature.Summary,
                (0x0700, 0x0080) => CrystalReportFeature.RunningTotal,
                (0x0700, CrystalSqlExpressionDeclaration.Tag) => CrystalReportFeature.SqlExpressionDeclaration,
                (0x0700, >= 0x008d and <= 0x0099) when (tag & 1) != 0 => CrystalReportFeature.Section,
                (0x0700, 0x009f) => CrystalReportFeature.FieldObject,
                (0x0700, 0x00a5) => CrystalReportFeature.TextObject,
                (0x0700, 0x00aa) => CrystalReportFeature.LineObject,
                (0x0700, 0x00ac) => CrystalReportFeature.BoxObject,
                (0x0700, 0x00af or 0x00b1) => CrystalReportFeature.PictureObject,
                (0x0700, 0x00a3) => CrystalReportFeature.SubreportObject,
                (0x0700, CrystalCrossTabRecords.OpeningTag) => CrystalReportFeature.CrossTabObject,
                (0x0700, CrystalChartRecords.OpeningTag) => CrystalReportFeature.ChartObject,
                _ => null
            };
            if (feature is { } kind) {
                features.TryGetValue(kind, out int count);
                features[kind] = count + 1;
            }
        }

        return new ReadOnlyDictionary<CrystalReportFeature, int>(features);
    }
}
