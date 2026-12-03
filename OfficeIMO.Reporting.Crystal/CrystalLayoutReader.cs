using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Maps the observed classic report bands to the shared pagination model.</summary>
internal sealed partial class CrystalLayoutReader {
    internal const string DatasetName = "Records";
    private const ushort Schema = 0x0700;
    private readonly IReadOnlyList<CrystalDatabaseField> _fields;
    private readonly ReportDataset _dataset;
    private readonly IReadOnlyList<ReportParameter> _parameters;
    private readonly IReadOnlyList<CrystalComputedField> _computedFields;
    private readonly OfficeLegacyImportLimits _limits;
    private readonly CancellationToken _token;
    private readonly List<(int Field, bool InGroup)> _sums = new();
    private readonly Dictionary<ushort, List<ReportPositionedBandItem>> _bands = new();
    private int _remainingCharacters;
    private bool _requiresPageScope;
    private bool _requiresPrintDate;
    private bool _hasGroupBands;

    private CrystalLayoutReader(IReadOnlyList<CrystalDatabaseField> fields, CrystalCompiledDefinition compiled,
        OfficeLegacyImportLimits limits, CancellationToken token) {
        _fields = fields;
        _dataset = compiled.Dataset;
        _parameters = compiled.Parameters;
        _computedFields = compiled.ComputedFields;
        _limits = limits;
        _token = token;
        _remainingCharacters = limits.MaxTextCharacters;
    }

    internal static ReportDefinition Read(byte[] data, IReadOnlyList<CrystalDatabaseField> fields, CrystalCompiledDefinition compiled,
        int defaultMarginTwips, OfficeLegacyImportLimits limits,
        CancellationToken cancellationToken) =>
        new CrystalLayoutReader(fields, compiled, limits, cancellationToken).ReadLayout(data, defaultMarginTwips);

    private ReportDefinition ReadLayout(byte[] data, int defaultMarginTwips) {
        var reader = new CrystalRecordReader(data);
        var margins = Array.Empty<int>();
        double width = 0;
        double height = 0;
        while (reader.Remaining != 0) {
            _token.ThrowIfCancellationRequested();
            var value = reader.ReadRecord(out ushort tag, out ushort? schema);
            if (schema != Schema && !(schema == 0x0701 && tag is 0x0043 or 0x0044 or 0x0061 or 0x0062 or 0x007a)) {
                throw Unsupported($"Unsupported definition schema for record {tag:x4}.");
            }
            switch (tag) {
                case 0x0066: // PageSetup
                    Require(value.ReadNarrow() == 0 && value.ReadNarrow() is 0 or 4 && value.ReadNarrow() == 0,
                        "Special page setup");
                    margins = new int[4];
                    for (int i = 0; i < margins.Length; i++) {
                        int margin = value.ReadSignedInt32();
                        margins[i] = margin == int.MinValue ? defaultMarginTwips : margin;
                        Require(margins[i] >= 0, "Printer margins");
                    }
                    break;
                case 0x018e: // PaperRect
                    width = Points(value.ReadInt32());
                    height = Points(value.ReadInt32());
                    ReadUnsetReferences(value, 4);
                    Require(value.ReadUInt16() == 1 && value.Remaining == 0, "Paper options");
                    break;
                case 0x007f:
                    ReadSummary(value);
                    break;
                case 0x006c:
                    Require(ReadString(value).Length == 0 && ReadString(value).Length == 0, "Multi-column layout");
                    for (int i = 0; i < 4; i++) Require(value.ReadInt32() == 0, "Multi-column layout");
                    break;
                case 0x0082:
                    ReadAreaPair(reader, 0x0083, 0x008d, 0x008f, areaKind: 2);
                    break;
                case 0x0084:
                    ReadAreaPair(reader, 0x0085, 0x0091, 0x0093, areaKind: 1);
                    break;
                case 0x0086:
                    ReadAreaPair(reader, 0x0087, 0x0095, 0x0095, areaKind: 4, emptyFooter: true);
                    break;
                case 0x0088:
                    Require(!_hasGroupBands && value.Matches([0, 0, 0, 0, 0, 0, 0, 0, 57, 81, 7, 0,
                        0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255]), "Multiple or unqualified group areas");
                    ReadAreaPair(reader, 0x0089, 0x0097, 0x0099, areaKind: 3, grouped: true);
                    _hasGroupBands = true;
                    break;
                // Data rules already validated by CrystalReportProgram.
                case 0x0077: case 0x0160: case 0x016d: case 0x018b:
                case 0x007a when schema == 0x0701:
                    break;
                // Definition framing, inert database descriptors, saved-data and authoring metadata.
                case 0x0001: case 0x0002: case 0x0043: case 0x0044: case 0x0061: case 0x0062:
                case 0x0064: case 0x0065: case 0x0067: case 0x006f: case 0x0070: case 0x0073: case 0x0078:
                case 0x0079: case 0x0108: case 0x0109: case 0x010f: case 0x0110: case 0x0114: case 0x0115:
                case 0x0166: case 0x0112:
                case 0x0116: case 0x0117: case 0x0142: case 0x015f: case 0x016a: case 0x016b:
                case 0x0178: case 0x0179: case 0x017a: case 0x017b: case 0x017c:
                case 0x0189: case 0x018a: case 0x018c: case 0x018f:
                    break;
                default:
                    throw Unsupported($"Crystal definition record {tag:x4} is outside the classic positioned-band profile.");
            }
        }

        Require(margins.Length == 4 && width > Points((long)margins[0] + margins[1])
            && height > Points((long)margins[2] + margins[3]), "Missing or invalid paper size");
        Require(Bands(0x0095).Count == 1, "Missing or empty detail area");
        var pageHeader = Bands(0x0091);
        var pageBands = new ReportPageBands(Bands(0x008d).Concat(pageHeader).ToArray(), pageHeader, Bands(0x0093),
            _requiresPageScope, _requiresPrintDate);
        var detail = Bands(0x0095)[0];
        Require(_hasGroupBands == (_dataset.Execution?.HasGroups == true), "Unmatched group areas");
        ReportItem detailBody = _hasGroupBands
            ? new ReportPositionedGroupItem(DatasetName, Bands(0x0097), detail, Bands(0x0099))
            : detail;
        var body = new List<ReportItem> { detailBody };
        double bodyHeight = detailBody.Rectangle.Height;
        foreach (var band in Bands(0x008f)) {
            body.Add(band.AtDesignTop(bodyHeight));
            bodyHeight += band.Rectangle.Height;
        }
        var section = new ReportSection(width, height, Points(margins[0]), Points(margins[2]), Points(margins[1]),
            Points(margins[3]), bodyHeight, body, pageBands, UseStandardFontMetrics: true);
        return new ReportDefinition("Crystal-Classic-PositionedBands", new[] { _dataset },
            new[] { section }, CultureInfo.GetCultureInfo("en-US"), parameters: _parameters);
    }

    private IReadOnlyList<ReportPositionedBandItem> Bands(ushort tag) =>
        _bands.TryGetValue(tag, out var values) ? values : Array.Empty<ReportPositionedBandItem>();

    private void ReadAreaPair(CrystalRecordReader records, ushort pairEnd, ushort header, ushort footer, int areaKind,
        bool emptyFooter = false, bool grouped = false) {
        var code = records.ReadRecord(0x009b, Schema);
        Require(code.ReadNarrow() == areaKind && code.ReadUInt16() == 0 && code.Remaining == 0, "Area kind or group index");
        ReadArea(records, header);
        ReadArea(records, emptyFooter ? null : footer);
        if (grouped) {
            Require(records.ReadRecord(0x00e5, Schema).Remaining != 0 && records.ReadRecord(0x00e6, Schema).Remaining == 0,
                "Missing group definition");
        }
        Require(records.ReadRecord(pairEnd, Schema).Remaining == 0, "Area end record");
    }

    private void ReadArea(CrystalRecordReader records, ushort? bandType) {
        var area = records.ReadRecord(0x008a, Schema);
        area.Skip(4);
        int sectionCount = area.ReadUInt16();
        Require(bandType.HasValue || sectionCount == 0, "Detail footer");
        Require(bandType != 0x0095 || sectionCount <= 1, "Multiple repeating detail sections");
        records.ReadRecord(0x009c, Schema);
        ReadSectionFormat(records, sectionCount != 0, bandType, areaLevel: true);
        if (bandType is ushort tag) {
            if (!_bands.TryGetValue(tag, out var bands)) _bands[tag] = bands = new List<ReportPositionedBandItem>();
            Require(tag != 0x0095 || bands.Count == 0, "Multiple repeating detail areas");
            for (int i = 0; i < sectionCount; i++) {
                var band = records.ReadRecord(tag, Schema);
                var section = band.ReadRecord(0x008c, Schema);
                double height = Points(section.ReadInt32());
                section.Skip(2);
                int count = section.ReadUInt16();
                Require(height > 0 && band.Remaining == 0, "Invalid band height");
                records.ReadRecord(0x009d, Schema);
                ReadSectionFormat(records, true, tag, areaLevel: false);
                var objects = new List<ReportItem>();
                for (int j = 0; j < count; j++) objects.Add(ReadObject(records, tag));
                ReadBandEnd(records, (ushort)(tag + 1));
                bands.Add(new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, height), objects, tag == 0x0095 ? DatasetName : null));
            }
        }
        records.ReadRecord(0x008b, Schema);
    }

    private static void ReadBandEnd(CrystalRecordReader records, ushort endTag) {
        while (records.Remaining != 0) {
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            Require(schema == Schema, "Band record schema");
            if (tag == endTag) {
                Require(record.Remaining == 0, "Band end record");
                return;
            }
            // Designer rulers, guidelines and their object associations.
            Require(tag is 0x010a or 0x010b or 0x010d or 0x010e or 0x0112, $"Unqualified band record {tag:x4}");
        }
        throw new InvalidDataException("A Crystal band is missing its end record.");
    }

    private void ReadSummary(CrystalRecordReader wrapper) {
        var summary = wrapper.ReadRecord(0x007e, Schema);
        summary.ReadRecord(0x0071, Schema);
        Require(summary.ReadNarrow() == 0 && summary.ReadNarrow() == 0 && summary.ReadUInt16() == 0, "Non-sum summary");
        var field = ReadFieldReference(summary);
        Require(field.Pool == 0 && field.Index < _fields.Count
            && field.Name == _fields[field.Index].Name, "Unresolved sum field");
        ReadUnsetReferences(summary, 1);
        Require(summary.ReadUInt16() == 0 && summary.ReadNarrow() == 0 && summary.ReadNarrow() == 0
            && summary.Remaining == 0 && wrapper.ReadUInt16() == 1, "Conditional or percentage summary");
        int scope = wrapper.ReadUInt16();
        Require(scope is 0 or 1 && wrapper.Remaining == 0, "Summary scope");
        Require(_fields[field.Index].Type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency
            or CrystalSavedFieldType.Int32, "Non-numeric summary");
        _sums.Add((field.Index, scope == 1));
    }

    private string ReadString(CrystalRecordReader reader) => reader.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters);

    private (string Name, int Pool, int Index) ReadFieldReference(CrystalRecordReader reader) =>
        (ReadString(reader), reader.ReadNarrow(), reader.ReadUInt16());

    private void ReadUnsetReferences(CrystalRecordReader reader, int count) {
        for (int i = 0; i < count; i++) {
            var reference = ReadFieldReference(reader);
            Require(reference == (string.Empty, 0, 0xffff), "Conditional formatting");
        }
    }

    private static double Points(long twips) => twips / 20d;

    private static void Require(bool accepted, string feature) {
        if (!accepted) throw Unsupported(feature + " is outside the supported native report profile.");
    }

    private static ReportException Unsupported(string message) => new("CRYSTAL_PRINT_UNSUPPORTED", "Contents", message);
}
