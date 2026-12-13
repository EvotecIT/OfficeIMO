using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalSavedIndexCatalog {
    // A single binary column uses the memo directory with its own descriptor
    // and a zero-based record ordinal at the end of each saved row.
    private static void ValidateSavedPicture(byte[] definition, List<Field> fields, int memoFields,
        LegacyImportLimits limits, CancellationToken token) {
        var reader = new CrystalRecordReader(definition);
        var header = reader.ReadRecord(out ushort tag, out ushort? schema);
        if ((tag, schema) != (0x0064, 0x0700) || !header.Consume([0, 14, 0, 0, 0])
            || memoFields != 1 || fields.Count != 13 || !fields[11].IsApplicationPicture
            || fields[12].Type != CrystalSavedFieldType.String
            || fields.Any(field => field.Type == CrystalSavedFieldType.String && field.FixedStringWidth == 0)) {
            throw new NotSupportedException("Unsupported Crystal saved picture directory.");
        }
        var bindings = CrystalDatabaseField.ReadPushedFields(definition, limits, token);
        if (!bindings[11].IsThumbnail || bindings.Where((field, i) => field.Name != fields[i].Name).Any()) {
            throw new InvalidDataException("A saved picture field does not match the report binding.");
        }
    }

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
