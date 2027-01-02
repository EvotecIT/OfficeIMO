namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the framed children of a classic Crystal cross-tab object.</summary>
internal static class CrystalCrossTabRecords {
    internal const ushort OpeningTag = 0x00b9;
    internal const ushort ClosingTag = 0x00ba;
    internal const ushort HeaderTag = 0x00b8;
    private const ushort Schema = 0x0700;

    // XI stores the grouped grid's caption directory in reverse order of the field slots.
    internal static int GroupedLabel(int index, int count) => count - index - 1;

    internal static bool MatchesGroupedHeader(CrystalRecordReader header) =>
        header.Matches([1, 0, 0, 0, 0, 0, 0, 0, 3, 0, 3, 0, 9, 0, 1, 0, 1, 0, 0, 0, 0, 2, 208, 0, 0, 0, 0, 0, 187, 0, 0]);

    internal static bool MatchesReferences(CrystalRecordReader opening, bool grouped) =>
        opening.Consume([0, 0, 0, 0, 255, 255, 255, 255, 255, 255, 255, 255])
        && (grouped
            ? opening.Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 1])
            : opening.Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0]));

    internal static bool MatchesControls(CrystalRecordReader header, byte sizing, bool leading, bool integerRows, bool calendar) {
        int totals = leading ? 1 : 0;
        return header.Consume([sizing, 0, 0, 0, 0, 0, 0, 0, 2, 0, 2, 0, 4])
            && header.ReadUInt16() == totals && header.ReadUInt16() == totals
            && header.Consume([0, 0, 0, 0, 2, 208]) && header.ReadInt32() == 0
            && (integerRows ? header.Matches([0, sizing == 0 ? (byte)187 : (byte)180, 0, 70])
                : calendar ? header.Matches([0, 180, 0, 0]) : header.Remaining == 4);
    }

    internal static bool MatchesLine(CrystalRecordReader record, int line, bool calendarColumns) =>
        record.Matches([0, 0, 0, 0, 1, 0, 0, 0, 0, 0, calendarColumns && line >= 16 ? (byte)0 : (byte)1]);

    internal static bool MatchesSummaryOptions(CrystalRecordReader record, byte count) =>
        record.Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, count, 0, count, 0, 1, 0]);

    internal readonly record struct Cell(int X, int Y, int Width, int Height, int Row, int Column);

    internal static Cell ReadCell(CrystalRecordReader record) {
        var bounds = record.ReadRecord(0x00d6, Schema);
        if (record.Remaining != 0 || bounds.ReadInt32() != 100 || bounds.ReadInt32() != 100)
            throw new NotSupportedException("Unsupported cross-tab cell scale.");
        var cell = new Cell(bounds.ReadUInt16(), bounds.ReadUInt16(), bounds.ReadUInt16(),
            bounds.ReadUInt16(), bounds.ReadUInt16(), bounds.ReadUInt16());
        if (bounds.Remaining != 0) throw new NotSupportedException("Unexpected cross-tab cell properties.");
        return cell;
    }

    internal static void ReadBody(CrystalRecordReader records, CancellationToken token,
        Action<ushort, ushort?, CrystalRecordReader>? readChild = null, ushort? closingSchema = Schema) {
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if (tag == ClosingTag && (schema == Schema || schema == closingSchema) && record.Remaining == 0) return;
            // A cross-tab may not consume the boundary of its containing report or band.
            if (tag is 0x0001 or 0x0002 or >= 0x0082 and <= 0x009d or OpeningTag or ClosingTag
                or CrystalChartRecords.OpeningTag or CrystalChartRecords.MapOpening) break;
            readChild?.Invoke(tag, schema, record);
        }

        throw new InvalidDataException("A Crystal cross-tab is missing its end record before the enclosing report boundary.");
    }
}
