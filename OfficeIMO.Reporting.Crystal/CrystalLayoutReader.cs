using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Maps the observed classic report bands to the shared pagination model.</summary>
internal sealed partial class CrystalLayoutReader {
    internal const string DatasetName = "Records";
    private const ushort Schema = 0x0700;
    private readonly CrystalSavedIndexCatalog _catalog;
    private readonly OfficeLegacyImportLimits _limits;
    private readonly CancellationToken _token;
    private readonly List<int> _sums = new();
    private readonly Dictionary<ushort, List<ReportPositionedBandItem>> _bands = new();
    private int _remainingCharacters;

    private CrystalLayoutReader(CrystalSavedIndexCatalog catalog, OfficeLegacyImportLimits limits, CancellationToken token) {
        _catalog = catalog;
        _limits = limits;
        _token = token;
        _remainingCharacters = limits.MaxTextCharacters;
    }

    internal static ReportDefinition Read(byte[] data, CrystalSavedIndexCatalog catalog,
        int defaultMarginTwips, OfficeLegacyImportLimits limits, CancellationToken cancellationToken) =>
        new CrystalLayoutReader(catalog, limits, cancellationToken).ReadLayout(data, defaultMarginTwips);

    private ReportDefinition ReadLayout(byte[] data, int defaultMarginTwips) {
        var reader = new CrystalRecordReader(data);
        var margins = Array.Empty<int>();
        double width = 0;
        double height = 0;
        while (reader.Remaining != 0) {
            _token.ThrowIfCancellationRequested();
            var value = reader.ReadRecord(out ushort tag, out ushort? schema);
            if (schema != Schema && !(schema == 0x0701 && tag is 0x0043 or 0x0044 or 0x0061 or 0x0062)) {
                throw Unsupported($"Unsupported definition schema for record {tag:x4}.");
            }
            switch (tag) {
                case 0x0066: // PageSetup
                    for (int i = 0; i < 3; i++) Require(value.ReadNarrow() == 0, "Special page setup");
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
                case 0x0077:
                    var formula = value.ReadRecord(0x0076, Schema);
                    formula.ReadRecord(0x0071, Schema);
                    Require(formula.ReadUInt16() == 0 && ReadString(formula).Length == 0, "Selection or calculated formula");
                    break;
                case 0x006c:
                    Require(ReadString(value).Length == 0 && ReadString(value).Length == 0, "Multi-column layout");
                    for (int i = 0; i < 4; i++) Require(value.ReadInt32() == 0, "Multi-column layout");
                    break;
                case 0x0082:
                    ReadAreaPair(reader, 0x0083, 0x008d, 0x008f);
                    break;
                case 0x0084:
                    ReadAreaPair(reader, 0x0085, 0x0091, 0x0093);
                    break;
                case 0x0086:
                    ReadAreaPair(reader, 0x0087, 0x0095, 0x0095, emptyFooter: true);
                    break;
                case 0x016d:
                    while (value.Remaining != 0) Require(value.ReadUInt16() == 0, "Report prompts");
                    break;
                case 0x0160: // ReportOptions
                    value.Skip(2);
                    value.ReadNarrow();
                    Require(value.ReadUInt16() == 0, "Default substitution for null database values");
                    value.Skip(22);
                    Require(value.ReadUInt16() == 0, "Default substitution for other null values");
                    break;
                case 0x018b: // InteractiveSortEntry
                    Require(value.ReadInt32() == 0 && value.Remaining == 0, "Interactive sort override");
                    break;
                // Definition framing, inert database descriptors, saved-data and authoring metadata.
                case 0x0001: case 0x0002: case 0x0043: case 0x0044: case 0x0061: case 0x0062:
                case 0x0064: case 0x0065: case 0x0067: case 0x006f: case 0x0070: case 0x0073: case 0x0078:
                case 0x0108: case 0x0109: case 0x010f: case 0x0110: case 0x0114: case 0x0115:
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
        var pageBands = new ReportPageBands(Bands(0x008d).Concat(pageHeader).ToArray(), pageHeader, Bands(0x0093));
        var body = new List<ReportItem>();
        double bodyHeight = 0;
        foreach (var band in Bands(0x0095).Concat(Bands(0x008f))) {
            body.Add(band.AtDesignTop(bodyHeight));
            bodyHeight += band.Rectangle.Height;
        }
        var section = new ReportSection(width, height, Points(margins[0]), Points(margins[2]), Points(margins[1]),
            Points(margins[3]), bodyHeight, body, pageBands, UseStandardFontMetrics: true);
        var fields = _catalog.Fields.ToDictionary(field => field.Name, field => field.Name, StringComparer.Ordinal);
        var fieldTypes = _catalog.Fields.ToDictionary(field => field.Name, field => field.ClrType, StringComparer.Ordinal);
        return new ReportDefinition("Crystal-Classic-PositionedBands", new[] { new ReportDataset(DatasetName, fields, fieldTypes) },
            new[] { section }, CultureInfo.GetCultureInfo("en-US"));
    }

    private IReadOnlyList<ReportPositionedBandItem> Bands(ushort tag) =>
        _bands.TryGetValue(tag, out var values) ? values : Array.Empty<ReportPositionedBandItem>();

    private void ReadAreaPair(CrystalRecordReader records, ushort pairEnd, ushort header, ushort footer, bool emptyFooter = false) {
        var code = records.ReadRecord(0x009b, Schema);
        code.ReadNarrow();
        Require(code.ReadUInt16() == 0, "Grouped bands");
        ReadArea(records, header);
        ReadArea(records, emptyFooter ? null : footer);
        records.ReadRecord(pairEnd, Schema);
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
                var objects = new List<ReportTextItem>();
                for (int j = 0; j < count; j++) objects.Add(ReadObject(records, tag == 0x0095));
                records.ReadRecord((ushort)(tag + 1), Schema);
                bands.Add(new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, height), objects, tag == 0x0095 ? DatasetName : null));
            }
        }
        records.ReadRecord(0x008b, Schema);
    }

    private void ReadSummary(CrystalRecordReader wrapper) {
        var summary = wrapper.ReadRecord(0x007e, Schema);
        summary.ReadRecord(0x0071, Schema);
        Require(summary.ReadNarrow() == 0 && summary.ReadNarrow() == 0 && summary.ReadUInt16() == 0, "Non-sum summary");
        var field = ReadFieldReference(summary);
        Require(field.Pool == 0 && field.Index < _catalog.Fields.Count
            && field.Name == _catalog.Fields[field.Index].Name, "Unresolved sum field");
        ReadUnsetReferences(summary, 1);
        Require(summary.ReadUInt16() == 0 && summary.ReadNarrow() == 0 && summary.ReadNarrow() == 0
            && summary.Remaining == 0 && wrapper.ReadUInt16() == 1 && wrapper.ReadUInt16() == 0
            && wrapper.Remaining == 0, "Conditional or percentage summary");
        Require(_catalog.Fields[field.Index].Type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency
            or CrystalSavedFieldType.Int32, "Non-numeric summary");
        _sums.Add(field.Index);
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
