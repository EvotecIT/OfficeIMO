namespace OfficeIMO.Reporting.Crystal;

internal sealed record CrystalDetailValueGridRecords(CrystalRecordReader Group, IReadOnlyList<CrystalRecordReader> Summaries);

/// <summary>Reads the scope and source of a classic Crystal chart.</summary>
internal static class CrystalChartRecords {
    internal const ushort OpeningTag = 0x00b4;
    internal const ushort ClosingTag = 0x00b5;
    internal const ushort MapOpening = 0x00b6;
    internal const ushort MapClosing = 0x00b7;
    private const ushort Schema = 0x0700;

    // Locate the end without interpreting the chart source. Inventory and field discovery
    // can still describe a framed chart whose source profile the program cannot execute.
    internal static void Skip(CrystalRecordReader records, CancellationToken token, Action<CrystalRecordReader>? discoverGridField = null,
        Action<ushort, ushort?, CrystalRecordReader>? readChild = null, bool map = false, ushort? closingSchema = Schema) {
        int gridOptions = 0;
        int gridSummaries = 0;
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if (tag == (map ? MapClosing : ClosingTag) && (schema == Schema || schema == closingSchema) && record.Remaining == 0) return;
            if (tag is 0x0001 or 0x0002 or 0x0077 or >= 0x0082 and <= 0x009d
                or 0x009f or 0x00a3 or 0x00a5 or 0x00aa or 0x00ac or 0x00af
                or OpeningTag or ClosingTag or MapOpening or MapClosing or CrystalCrossTabRecords.OpeningTag or CrystalCrossTabRecords.ClosingTag) break;
            readChild?.Invoke(tag, schema, discoverGridField is null ? record : record.Fork());
            if (discoverGridField is null || schema != Schema) continue;
            if (gridSummaries != 0 && tag == 0x007f) {
                discoverGridField(record);
                gridSummaries--;
                continue;
            }
            // The single-summary directory also appears in older charts with local aliases.
            // A monthly grid must resolve both fields from independent report references.
            gridSummaries = tag == 0x0126 ? DetailGridSummaryCount(record, gridOptions, allowMonthGrid: false) : 0;
            gridOptions = 0;
            if (tag == 0x011c && record.Remaining == 5 && record.Consume([0, 0, 0])) {
                gridOptions = record.ReadUInt16();
            }
        }
        throw MissingEnd();
    }

    internal static (int? CrossTabKey, CrystalDetailValueGridRecords? DetailGrid) Read(CrystalRecordReader opening,
        CrystalRecordReader records, bool allowDetailGrid = false, bool versionTwelve = false, bool allowMonthGrid = false) {
        ReadObject(opening);
        records.ReadRecord(0x00be, Schema);
        records.ReadRecord(0x00fd, Schema);
        records.ReadRecord(0x00ed, Schema);
        records.ReadRecord(0x0009, Schema);
        var source = ReadSource(records, allowGroupOptionOne: true, allowDetailGrid, versionTwelve, allowMonthGrid);
        return (source.CrossTabKey, source.DetailGrid);
    }

    internal static CrystalRecordReader ReadObject(CrystalRecordReader opening) {
        var header = opening.ReadRecord(0x00b3, Schema);
        var chart = header.ReadRecord(0x00ae, Schema);
        Require(header.Remaining == 0 && opening.Remaining == 4, "Chart object framing");
        return chart;
    }

    internal static (int? CrossTabKey, CrystalRecordReader? GroupSummary, int GroupOptions, CrystalRecordReader Presentation,
        CrystalDetailValueGridRecords? DetailGrid) ReadSource(CrystalRecordReader records, bool allowGroupOptionOne, bool allowDetailGrid = false, bool versionTwelve = false, bool allowMonthGrid = false) {
        ReadEmpty(records, 0x0128);

        var source = records.ReadRecord(0x011c, Schema);
        Require(source.Remaining == 5 && source.ReadUInt16() == 0, "Chart source profile");
        int kind = source.ReadNarrow();
        int options = source.ReadUInt16();
        int? crossTabKey = null;
        CrystalRecordReader? groupSummary = null;
        CrystalDetailValueGridRecords? detailGrid = null;
        switch (kind, options) {
            case (0, 1):
            case (0, 2) when allowDetailGrid:
                detailGrid = ReadChartGrid(records, options, allowDetailGrid, allowMonthGrid);
                break;
            // The grouped source options use the same record boundaries. Layout validates the
            // option against the particular chart presentation.
            case (1, 1) when allowGroupOptionOne:
            case (1, 10) when versionTwelve:
            case (1, 2):
                groupSummary = records.ReadRecord(0x011f, Schema);
                Require(groupSummary.Remaining != 0, "Chart source record 011f");
                ReadEmpty(records, 0x0120);
                break;
            case (9, 1) when versionTwelve:
            case (2, 1):
                var binding = records.ReadRecord(0x0122, Schema);
                int id = binding.ReadUInt16();
                Require((id >> 8) != 0 && (id & 0xff) == 1 && binding.Matches([0, 0, 0, 0, 0, 1]),
                    "Cross-tab chart source");
                crossTabKey = id >> 8;
                ReadEmpty(records, 0x0123);
                break;
            default:
                throw new NotSupportedException("The Crystal chart source is outside the qualified object profiles.");
        }

        ReadEmpty(records, 0x011d);
        var presentation = records.ReadRecord(0x0121, Schema);
        ReadEmpty(records, 0x0129);
        if (records.Remaining == 0 ||
            records.ReadRecord(out ushort end, out ushort? schema).Remaining != 0 || end != ClosingTag || schema != Schema) {
            throw MissingEnd();
        }
        return (crossTabKey, groupSummary, groupSummary is null ? 0 : options, presentation, detailGrid);
    }

    private static CrystalDetailValueGridRecords? ReadChartGrid(CrystalRecordReader records, int options, bool allowDetailGrid, bool allowMonthGrid) {
        var directory = ReadNonempty(records, 0x0126);
        int summaryCount = allowDetailGrid ? DetailGridSummaryCount(directory, options, allowMonthGrid) : 0;
        bool detail = summaryCount != 0;
        Require(detail || options == 1, "Detail value grid directory");
        // These summaries and the group are local to the chart object.
        var summaries = new CrystalRecordReader[detail ? summaryCount : 1];
        for (int i = 0; i < summaries.Length; i++) summaries[i] = ReadNonempty(records, 0x007f);
        var group = ReadNonempty(records, 0x00e5);
        ReadEmpty(records, 0x00e6);
        for (int i = 0; i < 2; i++) {
            var marker = records.ReadRecord(0x013f, Schema);
            Require(detail ? marker.Matches([0, 0]) : marker.Remaining == 2, "Chart source grouping");
            ReadEmpty(records, 0x0140);
        }
        ReadEmpty(records, 0x0127);
        return detail ? new CrystalDetailValueGridRecords(group, summaries) : null;
    }

    private static int DetailGridSummaryCount(CrystalRecordReader record, int options, bool allowMonthGrid) {
        if (options is not (1 or 2) || record.Remaining < 4) return 0;
        byte count = record.PeekByte(3);
        if (count != options + 1 && !(allowMonthGrid && options == 1 && count == 1)) return 0;
        return record.Matches([0, 0, 0, count, 0, 0, 0, 1, 0, 0, 0, 1, 0, count,
            .. new byte[4 * count + 4], 0, 1, 0, 0, 255, 255]) ? count : 0;
    }

    private static void ReadEmpty(CrystalRecordReader records, ushort tag) =>
        Require(records.ReadRecord(tag, Schema).Remaining == 0, $"Chart boundary {tag:x4}");

    private static CrystalRecordReader ReadNonempty(CrystalRecordReader records, ushort tag) {
        var record = records.ReadRecord(tag, Schema);
        Require(record.Remaining != 0, $"Chart source record {tag:x4}");
        return record;
    }

    private static InvalidDataException MissingEnd() =>
        new("A Crystal chart is missing its end record before the enclosing report boundary.");

    private static void Require(bool condition, string location) {
        if (!condition) throw new NotSupportedException($"The Crystal {location} is outside the qualified object profiles.");
    }
}
