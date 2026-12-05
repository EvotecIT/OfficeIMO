using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Internal;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Decodes the packed inline records into the typed table used for report data binding.</summary>
internal static class CrystalSavedIndex {
    private const int RowsPerBatch = 1000;
    private static readonly UnicodeEncoding StrictUtf16 = new(bigEndian: false, byteOrderMark: false, throwOnInvalidBytes: true);

    internal static int ReserveDecodedBytes(CrystalSavedIndexCatalog catalog, int bytesAlreadyDecoded,
        int maxResourceBytes, CancellationToken token) {
        int remaining = maxResourceBytes - bytesAlreadyDecoded;
        int initial = remaining;
        foreach (var batch in catalog.Batches) {
            token.ThrowIfCancellationRequested();
            long length = DecodedBatchLength(batch);
            if (length > remaining) throw ResourceLimit(maxResourceBytes);
            remaining -= (int)length;
        }
        return initial - remaining;
    }

    internal static DataTable Read(Stream stream, CrystalSavedIndexCatalog catalog, byte[] formatKey,
        OfficeLegacyImportLimits limits, int bytesAlreadyDecoded, CancellationToken cancellationToken) {
        var lastBatch = catalog.Batches[catalog.Batches.Count - 1];
        if (stream.Length != (long)lastBatch.Offset + lastBatch.Length) {
            throw new InvalidDataException("The Crystal saved index has a different length from its batch directory.");
        }

        var table = new DataTable("SavedRecords") { Locale = CultureInfo.InvariantCulture, MinimumCapacity = catalog.RecordCount };
        try {
            foreach (var field in catalog.Fields) table.Columns.Add(field.Name, field.ClrType);
            int remainingBytes = limits.MaxResourceBytes - bytesAlreadyDecoded;
            int remainingCharacters = limits.MaxTextCharacters - catalog.Fields.Sum(field => field.Name.Length);
            int lastPresenceByte = catalog.PresenceBytes - 1;
            int usedBitsInLastByte = catalog.Fields.Count - lastPresenceByte * 8;
            int? mirroredCurrencyField = null;
            for (int batchOrdinal = 0; batchOrdinal < catalog.Batches.Count; batchOrdinal++) {
                cancellationToken.ThrowIfCancellationRequested();
                var batch = catalog.Batches[batchOrdinal];
                int headerLength = BatchHeaderLength(batch);
                long logicalLength = DecodedBatchLength(batch);
                if (logicalLength > remainingBytes) {
                    throw ResourceLimit(limits.MaxResourceBytes);
                }

                var iv = new byte[16];
                WriteInt32(iv, 0, RowsPerBatch);
                WriteInt32(iv, 4, batch.Rows);
                WriteInt32(iv, 8, catalog.RecordWidth);
                WriteInt32(iv, 12, batchOrdinal);
                var compressed = new byte[batch.Length];
                stream.ReadExactly(compressed);
                byte[] logical = CrystalDefinitionPayload.InflateBatch(compressed, formatKey, iv, (int)logicalLength, cancellationToken);
                remainingBytes -= logical.Length;
                if (OfficeLegacyImportBuffer.ReadUInt16(logical, 0) != 2 || ReadInt32(logical, 2) != batch.Rows
                    || ReadInt32(logical, 6) != catalog.RecordWidth || ReadInt32(logical, 10) != RowsPerBatch) {
                    throw new InvalidDataException("The Crystal saved index batch header disagrees with its directory.");
                }
                if (batchOrdinal == 0 && (logical[headerLength + lastPresenceByte] >> usedBitsInLastByte) == 1) {
                    mirroredCurrencyField = catalog.FindMirroredCurrencyField(limits, cancellationToken);
                    if (mirroredCurrencyField is null) {
                        throw new NotSupportedException("The Crystal saved record has an unqualified field-presence bitmap.");
                    }
                }
                int expectedExtraPresence = mirroredCurrencyField.HasValue ? 1 : 0;
                var layout = GetLayout(catalog, batch, mirroredCurrencyField.HasValue);
                for (int row = 0; row < batch.Rows; row++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int start = headerLength + row * batch.Width;
                    int extraPresence = logical[start + lastPresenceByte] >> usedBitsInLastByte;
                    if (extraPresence != expectedExtraPresence) {
                        throw new NotSupportedException(extraPresence <= 1 && catalog.CanContainCurrencyMirror
                            ? "The Crystal saved field-presence bitmap changes Currency mirror mode between rows."
                            : "The Crystal saved record has an unqualified field-presence bitmap.");
                    }
                    if (mirroredCurrencyField is int mirroredField) {
                        int sourceOffset = start + layout[mirroredField].Offset;
                        int mirrorOffset = start + batch.Width - CrystalSavedIndexCatalog.CurrencyMirrorTailWidth;
                        if ((logical[start] & (1 << mirroredField)) == 0
                            || ReadInt32(logical, sourceOffset) != ReadInt32(logical, mirrorOffset)
                            || ReadInt32(logical, sourceOffset + sizeof(int)) != ReadInt32(logical, mirrorOffset + sizeof(int))) {
                            throw new NotSupportedException("The Crystal saved Currency mirror does not match its projected field.");
                        }
                    }
                    var values = new object[layout.Length];
                    for (int column = 0; column < layout.Length; column++) {
                        var slot = layout[column];
                        int offset = start + slot.Offset;
                        bool present = (logical[start + column / 8] & (1 << (column % 8))) != 0;
                        values[column] = present
                            ? ReadValue(logical, offset, slot, ref remainingCharacters, limits.MaxTextCharacters)
                            : ReadAbsentValue(logical, offset, slot);
                    }
                    table.Rows.Add(values);
                }
            }
            return table;
        } catch {
            table.Dispose();
            throw;
        }
    }

    private static int BatchHeaderLength(CrystalSavedIndexCatalog.Batch batch) => 18 + 2 * batch.Rows;

    private static long DecodedBatchLength(CrystalSavedIndexCatalog.Batch batch) => BatchHeaderLength(batch) + (long)batch.Rows * batch.Width;

    private static OfficeInspectionResourceLimitException ResourceLimit(int maximum) =>
        new("crystal-saved-data", nameof(OfficeLegacyImportLimits.MaxResourceBytes), maximum);

    private static (CrystalSavedFieldType Type, int Offset, int Width)[] GetLayout(CrystalSavedIndexCatalog catalog,
        CrystalSavedIndexCatalog.Batch batch, bool hasCurrencyMirror) {
        var layout = new (CrystalSavedFieldType, int, int)[catalog.Fields.Count];
        int priorEnd = catalog.PresenceBytes;
        int compactedBytes = 0;
        int triple = 0;
        for (int i = 0; i < layout.Length; i++) {
            var field = catalog.Fields[i];
            int start = field.Offset - compactedBytes;
            int end;
            if (field.Type == CrystalSavedFieldType.String) {
                int uncompressedBoundary = batch.Columns[triple];
                if (hasCurrencyMirror && (field.FixedStringWidth == 0 || uncompressedBoundary != start + field.FixedStringWidth
                    || batch.Columns[triple + 1] != catalog.RecordWidth - compactedBytes - uncompressedBoundary)) {
                    throw new NotSupportedException("The Crystal saved Currency mirror string directory disagrees with its declared field boundaries.");
                }
                end = batch.Columns[triple + 2];
                triple += 3;
                if (uncompressedBoundary < end || uncompressedBoundary > catalog.RecordWidth - compactedBytes
                    || (end - start) % 2 != 0) {
                    throw new InvalidDataException("A Crystal saved string has invalid packed boundaries.");
                }
                compactedBytes += uncompressedBoundary - end;
            } else {
                end = start + (field.Type switch {
                    CrystalSavedFieldType.Int16 => 2,
                    CrystalSavedFieldType.Int32 => 4,
                    _ => 8
                });
            }
            if (start < priorEnd || end <= start || end > batch.Width) {
                throw new InvalidDataException("A packed Crystal field overlaps another field or exceeds its row.");
            }
            layout[i] = (field.Type, start, end - start);
            priorEnd = end;
        }
        if (catalog.RecordWidth - compactedBytes != batch.Width) {
            throw new InvalidDataException("The compacted Crystal field widths disagree with the saved batch stride.");
        }
        if (hasCurrencyMirror && priorEnd + CrystalSavedIndexCatalog.CurrencyMirrorTailWidth != batch.Width) {
            throw new NotSupportedException("The Crystal saved Currency mirror has an unqualified packed offset.");
        }
        return layout;
    }

    private static object ReadAbsentValue(byte[] bytes, int offset, (CrystalSavedFieldType Type, int Offset, int Width) slot) {
        if (slot.Type is not (CrystalSavedFieldType.String or CrystalSavedFieldType.Int32 or CrystalSavedFieldType.Number or CrystalSavedFieldType.DateTime)) {
            throw new NotSupportedException("An absent Crystal saved field is outside the qualified string, Int32, Number and date profiles.");
        }

        for (int i = 0; i < slot.Width; i++) {
            if (bytes[offset + i] != 0) {
                throw new NotSupportedException("An absent Crystal saved field contains unqualified payload data.");
            }
        }

        // A cleared presence bit distinguishes a zeroed null slot from a stored zero or empty string.
        return DBNull.Value;
    }

    private static object ReadValue(byte[] bytes, int offset, (CrystalSavedFieldType Type, int Offset, int Width) slot,
        ref int remainingCharacters, int characterLimit) {
        switch (slot.Type) {
            case CrystalSavedFieldType.Int16:
                return unchecked((short)OfficeLegacyImportBuffer.ReadUInt16(bytes, offset));
            case CrystalSavedFieldType.Int32:
                return ReadInt32(bytes, offset);
            case CrystalSavedFieldType.Number:
            case CrystalSavedFieldType.Currency:
                long bits = unchecked((uint)ReadInt32(bytes, offset) | ((long)ReadInt32(bytes, offset + 4) << 32));
                double scaled = BitConverter.Int64BitsToDouble(bits);
                if (double.IsNaN(scaled) || double.IsInfinity(scaled)) {
                    throw new InvalidDataException("A Crystal saved number must be finite.");
                }
                if (slot.Type == CrystalSavedFieldType.Number) return scaled / 100;
                const double Int64UpperBound = 9223372036854775808d;
                if (scaled < long.MinValue || scaled >= Int64UpperBound || scaled != Math.Truncate(scaled)) {
                    throw new NotSupportedException("The Crystal saved currency is outside the qualified integral-cents profile.");
                }
                return (long)scaled / 100m;
            case CrystalSavedFieldType.DateTime:
                int julianDay = ReadInt32(bytes, offset);
                // The date-only field stores the truncated Julian day at midnight.
                const int firstManagedDay = 1721425;
                long days = (long)julianDay - firstManagedDay;
                if (days < 0 || days > DateTime.MaxValue.Ticks / TimeSpan.TicksPerDay
                    || ReadInt32(bytes, offset + 4) != 0) {
                    throw new NotSupportedException("The Crystal saved date is outside the qualified date-only value profile.");
                }
                return new DateTime(days * TimeSpan.TicksPerDay);
            case CrystalSavedFieldType.String:
                int length = 0;
                while (length < slot.Width && (bytes[offset + length] != 0 || bytes[offset + length + 1] != 0)) length += 2;
                int characters = length / 2;
                if (characters > remainingCharacters) {
                    throw new OfficeInspectionResourceLimitException("crystal-saved-data", nameof(OfficeLegacyImportLimits.MaxTextCharacters), characterLimit);
                }
                remainingCharacters -= characters;
                return StrictUtf16.GetString(bytes, offset, length);
            default:
                throw new NotSupportedException($"Crystal saved field type {(int)slot.Type} is unsupported.");
        }
    }

    private static int ReadInt32(byte[] bytes, int offset) => OfficeLegacyImportBuffer.ReadInt32(bytes, offset);

    private static void WriteInt32(byte[] bytes, int offset, int value) {
        for (int i = 0; i < 4; i++) bytes[offset + i] = (byte)(value >> (i * 8));
    }
}
