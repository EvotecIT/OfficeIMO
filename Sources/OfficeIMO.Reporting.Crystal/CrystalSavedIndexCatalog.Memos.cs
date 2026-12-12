namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalSavedIndexCatalog {
    private sealed record MemoDirectory(int StreamId, int Length);
    internal sealed record MemoLayout(int StreamId, int Count, Batch Lookup, int CompressedBytes);

    internal const int MemoEntryWidth = 12;
    internal static int MemoCapacity(int count) => 10240 / (MemoEntryWidth * count);

    private static Batch ReadMemoBatch(CrystalRecordReader directory, int rows, int width, int offset, int end) {
        var record = directory.ReadRecord(0x006d, 0x0800);
        if (record.ReadInt32() != rows || record.ReadInt32() != width || record.ReadInt32() != offset
            || offset >= end || record.ReadInt32() != end - offset || !record.Matches(new byte[12])) {
            throw new InvalidDataException("The Crystal memo batch does not match its saved index directory.");
        }
        return new Batch(rows, width, offset, end - offset, []);
    }
}
