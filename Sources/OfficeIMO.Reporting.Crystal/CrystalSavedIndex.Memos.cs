using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

internal static partial class CrystalSavedIndex {
    private static object[] ReadMemos(Stream rows, Stream? values, CrystalSavedIndexCatalog.MemoLayout layout,
        IReadOnlyList<CrystalSavedIndexCatalog.Field> fields, byte[]? formatKey, ref int remainingBytes, int maximumBytes,
        ref int remainingCharacters, int characterLimit, int maximumPixels, CancellationToken token) {
        if (values is null || values.Length != layout.CompressedBytes) {
            throw new InvalidDataException("The Crystal memo stream length disagrees with its directory.");
        }
        var batch = layout.Lookup;
        var index = ReadBatch(rows, batch, batch.Width, 0, formatKey, 3, ref remainingBytes, maximumBytes, token,
            CrystalSavedIndexCatalog.MemoCapacity(layout.Count));
        var columns = Enumerable.Range(0, fields.Count).Where(i => fields[i].Type is CrystalSavedFieldType.Memo or CrystalSavedFieldType.Picture).ToArray();
        bool picture = fields[columns[0]].IsApplicationPicture;
        int remainingPixels = maximumPixels;
        int start = BatchHeaderLength(batch);
        int length = 0;
        var sizes = new Dictionary<int, int>();
        var entries = new int[batch.Rows * layout.Count];
        for (int i = 0; i < entries.Length; i++) {
            token.ThrowIfCancellationRequested();
            int entry = start + i * CrystalSavedIndexCatalog.MemoEntryWidth;
            // A text descriptor identifies a column. The single-picture directory
            // has marker 17 instead. Offsets and lengths are in bytes for both.
            int column = OfficeLegacyImportBuffer.ReadUInt16(index, entry);
            int offset = ReadInt32(index, entry + 4);
            int size = ReadInt32(index, entry + 8);
            if (column != (picture ? 17 : columns[i % columns.Length]) || size < 0
                || (!picture && (size & 1) != 0) || offset < 0 || offset > length) {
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
            if (picture) {
                // Preserve the stored PNG bytes as a single spreadsheet-safe text value.
                // No image conversion or external resource resolution is involved.
                if (size > 24573) throw new NotSupportedException("A saved picture exceeds one Base64 worksheet cell.");
                int encoded = (size + 2) / 3 * 4;
                if (encoded > remainingCharacters) {
                    throw new OfficeInspectionResourceLimitException("crystal-saved-data", nameof(LegacyImportLimits.MaxTextCharacters), characterLimit);
                }
                remainingCharacters -= encoded;
                var bytes = new byte[size];
                Buffer.BlockCopy(payload, offset + 4, bytes, 0, size);
                if (!OfficeImageReader.TryIdentifyByContent(bytes, null, token, out var info)
                    || info.Format != OfficeImageFormat.Png || info.Width != 4 || info.Height != 4) {
                    throw new InvalidDataException("Invalid saved picture metadata.");
                }
                int pixels = info.Width * info.Height;
                if (pixels > remainingPixels) {
                    throw new OfficeInspectionResourceLimitException("crystal-saved-data", nameof(LegacyImportLimits.MaxImagePixels), maximumPixels);
                }
                remainingPixels -= pixels;
                if (pixels * 4 > remainingBytes) throw ResourceLimit(maximumBytes);
                remainingBytes -= pixels * 4;
                if (!OfficePngReader.TryDecode(bytes, token, out _)) {
                    throw new InvalidDataException("Invalid saved picture payload.");
                }
                results[i] = Convert.ToBase64String(bytes);
                continue;
            }
            int characters = size / 2 - 1;
            if (characters > remainingCharacters) {
                throw new OfficeInspectionResourceLimitException("crystal-saved-data", nameof(LegacyImportLimits.MaxTextCharacters), characterLimit);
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
