namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the framed children of a classic Crystal cross-tab object.</summary>
internal static class CrystalCrossTabRecords {
    internal const ushort OpeningTag = 0x00b9;
    internal const ushort ClosingTag = 0x00ba;
    internal const ushort HeaderTag = 0x00b8;
    private const ushort Schema = 0x0700;

    internal static bool MatchesGroupedHeader(CrystalRecordReader header) =>
        header.Matches([1, 0, 0, 0, 0, 0, 0, 0, 3, 0, 3, 0, 9, 0, 1, 0, 1, 0, 0, 0, 0, 2, 208, 0, 0, 0, 0, 0, 187, 0, 0]);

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
