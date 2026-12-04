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
    CrossTabObject
}

/// <summary>Distinct source and decoded-definition identities, authored features, and compilation results.</summary>
/// <remarks>Feature counts include hidden objects and system formula slots. Cross-tabs are counted as individual objects.</remarks>
internal sealed record CrystalReportInspection(string SourceSha256, string DefinitionSha256,
    IReadOnlyDictionary<CrystalReportFeature, int> Features) {
    internal ReportDefinition? Definition { get; init; }
    internal int? DeclaredSavedRows { get; init; }
    internal bool? RecordSelectionUsesParameters { get; init; }
    internal ReportException? DataDiagnostic { get; init; }
    internal ReportException? PrintDiagnostic => Definition?.PrintDiagnostic;

    internal static IReadOnlyDictionary<CrystalReportFeature, int> ReadFeatures(byte[] data, CancellationToken cancellationToken) {
        var features = new Dictionary<CrystalReportFeature, int>();
        var records = new CrystalRecordReader(data);
        while (records.Remaining != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if ((schema, tag) == (0x0700, 0x00b9)) {
                ReadCrossTabForInventory(record, records, cancellationToken);
            } else if ((schema, tag) == (0x0700, 0x00ba)) {
                throw new InvalidDataException("A Crystal cross-tab ends without an opening record.");
            }

            CrystalReportFeature? feature = (schema, tag) switch {
                (0x0700, 0x0073) => CrystalReportFeature.DatabaseField,
                (0x0701, 0x007a) => CrystalReportFeature.Parameter,
                (0x0700, 0x0077) => CrystalReportFeature.FormulaSlot,
                (0x0700, 0x00e5) => CrystalReportFeature.Group,
                (0x0700, 0x007f) => CrystalReportFeature.Summary,
                (0x0700, 0x0080) => CrystalReportFeature.RunningTotal,
                (0x0700, >= 0x008d and <= 0x0099) when (tag & 1) != 0 => CrystalReportFeature.Section,
                (0x0700, 0x009f) => CrystalReportFeature.FieldObject,
                (0x0700, 0x00a5) => CrystalReportFeature.TextObject,
                (0x0700, 0x00aa) => CrystalReportFeature.LineObject,
                (0x0700, 0x00ac) => CrystalReportFeature.BoxObject,
                (0x0700, 0x00af) => CrystalReportFeature.PictureObject,
                (0x0700, 0x00a3) => CrystalReportFeature.SubreportObject,
                (0x0700, 0x00b9) => CrystalReportFeature.CrossTabObject,
                _ => null
            };
            if (feature is { } kind) {
                features.TryGetValue(kind, out int count);
                features[kind] = count + 1;
            }
        }

        return new ReadOnlyDictionary<CrystalReportFeature, int>(features);
    }

    private static void ReadCrossTabForInventory(CrystalRecordReader opening, CrystalRecordReader records,
        CancellationToken cancellationToken) {
        opening.ReadRecord(0x00b8, 0x0700);
        while (records.Remaining != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if (tag == 0x00ba && schema == 0x0700 && record.Remaining == 0) return;
            // The object's row and column groups share record tags with the report's own groups.
            if (tag is 0x0001 or 0x0002 or >= 0x0082 and <= 0x009d or 0x00b9 or 0x00ba) break;
        }

        throw new InvalidDataException("A Crystal cross-tab is missing its end record before the enclosing report boundary.");
    }
}
