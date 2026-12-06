namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the scope and source of a classic Crystal chart.</summary>
internal static class CrystalChartRecords {
    internal const ushort OpeningTag = 0x00b4;
    internal const ushort ClosingTag = 0x00b5;
    private const ushort Schema = 0x0700;

    // Locate the end without interpreting the chart source. Inventory and field discovery
    // can still describe a framed chart whose source profile the program cannot execute.
    internal static void Skip(CrystalRecordReader records, CancellationToken token) {
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if (tag == ClosingTag && schema == Schema && record.Remaining == 0) return;
            if (tag is 0x0001 or 0x0002 or 0x0077 or >= 0x0082 and <= 0x009d
                or 0x009f or 0x00a3 or 0x00a5 or 0x00aa or 0x00ac or 0x00af
                or OpeningTag or ClosingTag or CrystalCrossTabRecords.OpeningTag or CrystalCrossTabRecords.ClosingTag) break;
        }
        throw MissingEnd();
    }

    internal static int? Read(CrystalRecordReader opening, CrystalRecordReader records) {
        ReadObject(opening);
        records.ReadRecord(0x00be, Schema);
        records.ReadRecord(0x00fd, Schema);
        records.ReadRecord(0x00ed, Schema);
        records.ReadRecord(0x0009, Schema);
        return ReadSource(records, allowGroupOptionOne: true).CrossTabKey;
    }

    internal static CrystalRecordReader ReadObject(CrystalRecordReader opening) {
        var header = opening.ReadRecord(0x00b3, Schema);
        var chart = header.ReadRecord(0x00ae, Schema);
        Require(header.Remaining == 0 && opening.Remaining == 4, "Chart object framing");
        return chart;
    }

    internal static (int? CrossTabKey, CrystalRecordReader? GroupSummary, int GroupOptions, CrystalRecordReader Presentation) ReadSource(
        CrystalRecordReader records, bool allowGroupOptionOne) {
        ReadEmpty(records, 0x0128);

        var source = records.ReadRecord(0x011c, Schema);
        Require(source.Remaining == 5 && source.ReadUInt16() == 0, "Chart source profile");
        int kind = source.ReadNarrow();
        int options = source.ReadUInt16();
        int? crossTabKey = null;
        CrystalRecordReader? groupSummary = null;
        switch (kind, options) {
            case (0, 1):
                // This chart declares its own summary and group, separate from report execution.
                ReadNonempty(records, 0x0126);
                ReadNonempty(records, 0x007f);
                ReadNonempty(records, 0x00e5);
                ReadEmpty(records, 0x00e6);
                for (int i = 0; i < 2; i++) {
                    Require(records.ReadRecord(0x013f, Schema).Remaining == 2, "Chart source grouping");
                    ReadEmpty(records, 0x0140);
                }
                ReadEmpty(records, 0x0127);
                break;
            // Both grouped source options use the same record boundaries. Layout validates the
            // option against the particular chart presentation.
            case (1, 1) when allowGroupOptionOne:
            case (1, 2):
                groupSummary = records.ReadRecord(0x011f, Schema);
                Require(groupSummary.Remaining != 0, "Chart source record 011f");
                ReadEmpty(records, 0x0120);
                break;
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
        return (crossTabKey, groupSummary, groupSummary is null ? 0 : options, presentation);
    }

    private static void ReadEmpty(CrystalRecordReader records, ushort tag) =>
        Require(records.ReadRecord(tag, Schema).Remaining == 0, $"Chart boundary {tag:x4}");

    private static void ReadNonempty(CrystalRecordReader records, ushort tag) =>
        Require(records.ReadRecord(tag, Schema).Remaining != 0, $"Chart source record {tag:x4}");

    private static InvalidDataException MissingEnd() =>
        new("A Crystal chart is missing its end record before the enclosing report boundary.");

    private static void Require(bool condition, string location) {
        if (!condition) throw new NotSupportedException($"The Crystal {location} is outside the qualified object profiles.");
    }
}
