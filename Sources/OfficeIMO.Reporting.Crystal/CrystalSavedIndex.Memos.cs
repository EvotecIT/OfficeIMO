using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Reporting.Crystal;

internal static partial class CrystalSavedIndex {
    private static object[] ReadMemos(Stream rows, Stream? values, CrystalSavedIndexCatalog.MemoLayout layout,
        IReadOnlyList<CrystalSavedIndexCatalog.Field> fields, byte[] formatKey, ref int remainingBytes, int maximumBytes,
        ref int remainingCharacters, int characterLimit, CancellationToken token) {
        if (values is null || values.Length != layout.CompressedBytes) {
            throw new InvalidDataException("The Crystal memo stream length disagrees with its directory.");
        }
        var batch = layout.Lookup;
        var index = ReadBatch(rows, batch, batch.Width, 0, formatKey, 3, ref remainingBytes, maximumBytes, token,
            CrystalSavedIndexCatalog.MemoCapacity(layout.Count));
        var columns = Enumerable.Range(0, fields.Count).Where(i => fields[i].Type == CrystalSavedFieldType.Memo).ToArray();
        int start = BatchHeaderLength(batch);
        int length = 0;
        var sizes = new Dictionary<int, int>();
        var entries = new int[batch.Rows * layout.Count];
        for (int i = 0; i < entries.Length; i++) {
            token.ThrowIfCancellationRequested();
            int entry = start + i * CrystalSavedIndexCatalog.MemoEntryWidth;
            // Each descriptor names a database column, then a producer word,
            // a byte offset and the size including the UTF-16 terminator.
            int column = OfficeLegacyImportBuffer.ReadUInt16(index, entry);
            int offset = ReadInt32(index, entry + 4);
            int size = ReadInt32(index, entry + 8);
            if (column != columns[i % columns.Length] || size < 0 || (size & 1) != 0 || offset < 0 || offset > length) {
                throw new InvalidDataException("The Crystal memo descriptor has an invalid field, offset or size.");
            }
            if (offset == length) {
                if (size + 4L > remainingBytes - length) throw ResourceLimit(maximumBytes);
                sizes.Add(offset, size);
                length += size + 4;
            } else if (!sizes.TryGetValue(offset, out int prior) || prior != size) {
                throw new InvalidDataException("The Crystal memo descriptor does not reference a complete value.");
            }
            entries[i] = offset;
        }

        var iv = new byte[16];
        WriteInt32(iv, 0, layout.Count);
        WriteInt32(iv, 4, batch.Width);
        WriteInt32(iv, 8, CrystalSavedIndexCatalog.MemoEntryWidth);
        var compressed = new byte[layout.CompressedBytes];
        values.ReadExactly(compressed);
        byte[] payload;
        try {
            payload = CrystalDefinitionPayload.InflateBatch(compressed, formatKey, iv, length, token);
        } catch (OfficeDecompressionSizeLimitException ex) {
            throw new InvalidDataException("The Crystal memo values exceed the directory size.", ex);
        }
        remainingBytes -= length;
        var results = new object[entries.Length];
        for (int i = 0; i < entries.Length; i++) {
            token.ThrowIfCancellationRequested();
            int offset = entries[i];
            int size = sizes[offset];
            if (ReadInt32(payload, offset) != size) throw new InvalidDataException("A Crystal memo length disagrees with its descriptor.");
            if (size == 0) {
                results[i] = DBNull.Value;
                continue;
            }
            int characters = size / 2 - 1;
            if (characters > remainingCharacters) {
                throw new OfficeInspectionResourceLimitException("crystal-saved-data", nameof(OfficeLegacyImportLimits.MaxTextCharacters), characterLimit);
            }
            remainingCharacters -= characters;
            if (OfficeLegacyImportBuffer.ReadUInt16(payload, offset + 4 + size - 2) != 0) {
                throw new InvalidDataException("A Crystal memo has no string terminator.");
            }
            string text = ReadText(payload, offset + 4, size - 2);
            if (text.IndexOf('\0') >= 0) throw new InvalidDataException("A Crystal memo contains an embedded terminator.");
            results[i] = text;
        }
        return results;
    }
}
