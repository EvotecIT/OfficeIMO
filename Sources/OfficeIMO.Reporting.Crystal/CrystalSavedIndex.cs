using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Decodes the packed inline records into the typed table used for report data binding.</summary>
internal static partial class CrystalSavedIndex {
    internal const string SubreportMemoMessage = "Variable-length saved memos with subreports require fresh application rows.";
    private const int RowsPerBatch = 1000;
    private const ushort DatabaseBatchKind = 2;
    private const ushort FormulaBatchKind = 5;
    private static readonly UnicodeEncoding StrictUtf16 = new(bigEndian: false, byteOrderMark: false, throwOnInvalidBytes: true);

    internal static int ReserveDecodedBytes(CrystalSavedIndexCatalog catalog, int bytesAlreadyDecoded,
        int maxResourceBytes, CancellationToken token) {
        if (catalog.Memo is not null) {
            throw new NotSupportedException(SubreportMemoMessage);
        }
        int remaining = maxResourceBytes - bytesAlreadyDecoded;
        int initial = remaining;
        var batches = catalog.FormulaCache is { } formula ? catalog.Batches.Concat(formula.Batches) : catalog.Batches;
        foreach (var batch in batches) {
            token.ThrowIfCancellationRequested();
            long length = DecodedBatchLength(batch);
            if (length > remaining) throw ResourceLimit(maxResourceBytes);
            remaining -= (int)length;
        }
        return initial - remaining;
    }

    internal static DataTable Read(Stream stream, CrystalSavedIndexCatalog catalog, byte[]? formatKey,
        LegacyImportLimits limits, int bytesAlreadyDecoded, CancellationToken cancellationToken, Stream? formulaStream = null, Stream? memoStream = null) {
        // The catalog requires at least one batch; keep the reader safe for any other catalog source.
        if (catalog.Batches.Count == 0) throw new InvalidDataException("The Crystal saved index has no record batches.");
        var lastBatch = catalog.Batches[catalog.Batches.Count - 1];
        if (stream.Length != (long)lastBatch.Offset + lastBatch.Length + (catalog.Memo?.Lookup.Length ?? 0)) {
            throw new InvalidDataException("The Crystal saved index has a different length from its batch directory.");
        }

        int remainingBytes = limits.MaxResourceBytes - bytesAlreadyDecoded;
        if (catalog.FormulaCache is { } formula) {
            ArgumentNullException.ThrowIfNull(formulaStream);
            remainingBytes = ReadFormulaCache(formulaStream, formula, formatKey, remainingBytes, limits.MaxResourceBytes, cancellationToken);
        }
        var table = new DataTable("SavedRecords") { Locale = CultureInfo.InvariantCulture, MinimumCapacity = catalog.RecordCount };
        try {
            foreach (var field in catalog.Fields) table.Columns.Add(field.Name, field.ClrType);
            int remainingCharacters = limits.MaxTextCharacters - catalog.Fields.Sum(field => field.Name.Length);
            int lastPresenceByte = catalog.PresenceBytes - 1;
            int usedBitsInLastByte = catalog.Fields.Count - lastPresenceByte * 8;
            int? mirroredCurrencyField = null;
            bool picture = catalog.Fields.Any(field => field.IsApplicationPicture);
            object[]? memos = null;
            int memoIndex = 0;
            for (int batchOrdinal = 0; batchOrdinal < catalog.Batches.Count; batchOrdinal++) {
                cancellationToken.ThrowIfCancellationRequested();
                var batch = catalog.Batches[batchOrdinal];
                int headerLength = BatchHeaderLength(batch);
                byte[] logical = ReadBatch(stream, batch, catalog.RecordWidth, batchOrdinal, formatKey, DatabaseBatchKind,
                    ref remainingBytes, limits.MaxResourceBytes, cancellationToken);
                if (batchOrdinal == 0 && (logical[headerLength + lastPresenceByte] >> usedBitsInLastByte) == 1) {
                    mirroredCurrencyField = catalog.FindMirroredCurrencyField(limits, cancellationToken);
                    if (mirroredCurrencyField is null) {
                        throw new NotSupportedException("The Crystal saved record has an unqualified field-presence bitmap.");
                    }
                }
                int expectedExtraPresence = mirroredCurrencyField.HasValue ? 1 : 0;
                var layout = GetLayout(catalog, batch, mirroredCurrencyField.HasValue);
                if (catalog.Memo is { } memo && batchOrdinal == 0) {
                    // One lookup covers all row batches. Resume at the next row batch
                    // after decoding the lookup once, and retain the global entry index.
                    if (catalog.Batches.Count > 1) stream.Position = memo.Lookup.Offset;
                    memos = ReadMemos(stream, memoStream, memo, catalog.Fields, formatKey, ref remainingBytes, limits.MaxResourceBytes,
                        ref remainingCharacters, limits.MaxTextCharacters, limits.MaxImagePixels, cancellationToken);
                    if (catalog.Batches.Count > 1) stream.Position = catalog.Batches[1].Offset;
                }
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
                    if (picture && ReadInt32(logical, start + batch.Width - sizeof(int)) != table.Rows.Count) {
                        throw new InvalidDataException("A saved picture record has an inconsistent row ordinal.");
                    }
                    var values = new object[layout.Length];
                    for (int column = 0; column < layout.Length; column++) {
                        var slot = layout[column];
                        int offset = start + slot.Offset;
                        bool present = (logical[start + column / 8] & (1 << (column % 8))) != 0;
                        if (slot.Type is CrystalSavedFieldType.Memo or CrystalSavedFieldType.Picture) {
                            object value = memos![memoIndex++];
                            if (present == (value is DBNull) || ReadInt32(logical, offset) != 0) {
                                throw new InvalidDataException("The saved memo and row presence or locator disagree.");
                            }
                            values[column] = value;
                            continue;
                        }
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

    private static int ReadFormulaCache(Stream stream, CrystalSavedIndexCatalog.FormulaCacheLayout formula, byte[]? formatKey,
        int remainingBytes, int maximumBytes, CancellationToken token) {
        var last = formula.Batches[formula.Batches.Count - 1];
        if (stream.Length != (long)last.Offset + last.Length) {
            throw new InvalidDataException("The Crystal formula cache has a different length from its batch directory.");
        }
        // Validate the separate cache, then evaluate formulas from the report definition and typed database rows.
        for (int i = 0; i < formula.Batches.Count; i++) {
            token.ThrowIfCancellationRequested();
            ReadBatch(stream, formula.Batches[i], formula.Width, i, formatKey, FormulaBatchKind, ref remainingBytes, maximumBytes, token);
        }
        return remainingBytes;
    }

    private static byte[] ReadBatch(Stream stream, CrystalSavedIndexCatalog.Batch batch, int recordWidth, int ordinal,
        byte[]? formatKey, ushort kind, ref int remainingBytes, int maximumBytes, CancellationToken token, int capacity = RowsPerBatch) {
        long length = DecodedBatchLength(batch);
        if (length > remainingBytes) throw ResourceLimit(maximumBytes);
        var iv = new byte[16];
        WriteInt32(iv, 0, capacity);
        WriteInt32(iv, 4, batch.Rows);
        WriteInt32(iv, 8, recordWidth);
        WriteInt32(iv, 12, ordinal);
        var compressed = new byte[batch.Length];
        stream.ReadExactly(compressed);
        string label = kind == FormulaBatchKind ? "formula cache" : "saved index";
        byte[] logical;
        try {
            logical = CrystalDefinitionPayload.InflateBatch(compressed, formatKey, iv, (int)length, token);
        } catch (OfficeDecompressionSizeLimitException ex) {
            throw new InvalidDataException($"The Crystal {label} batch exceeds its declared decoded size.", ex);
        }
        remainingBytes -= logical.Length;
        if (OfficeLegacyImportBuffer.ReadUInt16(logical, 0) != kind || ReadInt32(logical, 2) != batch.Rows
            || ReadInt32(logical, 6) != recordWidth || ReadInt32(logical, 10) != capacity) {
            throw new InvalidDataException($"The Crystal {label} batch header disagrees with its directory.");
        }
        return logical;
    }

    private static int BatchHeaderLength(CrystalSavedIndexCatalog.Batch batch) => 18 + 2 * batch.Rows;

    private static long DecodedBatchLength(CrystalSavedIndexCatalog.Batch batch) => BatchHeaderLength(batch) + (long)batch.Rows * batch.Width;

    private static OfficeInspectionResourceLimitException ResourceLimit(int maximum) =>
        new("crystal-saved-data", nameof(LegacyImportLimits.MaxResourceBytes), maximum);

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
                bool matches = field.FixedStringWidth > 0 && uncompressedBoundary == start + field.FixedStringWidth
                    && batch.Columns[triple + 1] == catalog.RecordWidth - compactedBytes - uncompressedBoundary;
                if (hasCurrencyMirror && !matches) {
                    throw new NotSupportedException("The Crystal saved Currency mirror string directory disagrees with its declared field boundaries.");
                }
                if (field.FixedStringWidth > 0 && !matches) {
                    throw new InvalidDataException("A saved string boundary disagrees with its fixed declaration.");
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
                    CrystalSavedFieldType.Int32 or CrystalSavedFieldType.Date or CrystalSavedFieldType.Memo or CrystalSavedFieldType.Picture => 4,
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
        if (catalog.Fields.Any(field => field.IsApplicationPicture) && priorEnd + sizeof(int) != batch.Width) {
            throw new InvalidDataException("The saved picture record has an invalid packed tail.");
        }
        if (hasCurrencyMirror && priorEnd + CrystalSavedIndexCatalog.CurrencyMirrorTailWidth != batch.Width) {
            throw new NotSupportedException("The Crystal saved Currency mirror has an unqualified packed offset.");
        }
        return layout;
    }

    private static string ReadText(byte[] bytes, int offset, int length) {
        try {
            return StrictUtf16.GetString(bytes, offset, length);
        } catch (DecoderFallbackException error) {
            throw new InvalidDataException("A Crystal saved string contains invalid UTF-16.", error);
        }
    }

    private static object ReadAbsentValue(byte[] bytes, int offset, (CrystalSavedFieldType Type, int Offset, int Width) slot) {
        if (slot.Type is not (CrystalSavedFieldType.String or CrystalSavedFieldType.Int32 or CrystalSavedFieldType.Number
            or CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime)) {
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
                return ReadCurrency(scaled);
            case CrystalSavedFieldType.Date:
            case CrystalSavedFieldType.DateTime:
                int julianDay = ReadInt32(bytes, offset);
                // The date-only field stores the truncated Julian day at midnight.
                const int firstManagedDay = 1721425;
                long days = (long)julianDay - firstManagedDay;
                int seconds = slot.Type == CrystalSavedFieldType.DateTime ? ReadInt32(bytes, offset + 4) : 0;
                if (days < 0 || days > DateTime.MaxValue.Ticks / TimeSpan.TicksPerDay) {
                    throw new NotSupportedException("The Crystal saved date is outside the qualified date-only value profile.");
                }
                if (seconds is < 0 or >= 86400) {
                    throw new NotSupportedException("The Crystal saved time is outside the supported range of seconds since midnight.");
                }
                return new DateTime(days * TimeSpan.TicksPerDay + seconds * TimeSpan.TicksPerSecond, DateTimeKind.Unspecified);
            case CrystalSavedFieldType.String:
                int length = 0;
                while (length < slot.Width && (bytes[offset + length] != 0 || bytes[offset + length + 1] != 0)) length += 2;
                int characters = length / 2;
                if (characters > remainingCharacters) {
                    throw new OfficeInspectionResourceLimitException("crystal-saved-data", nameof(LegacyImportLimits.MaxTextCharacters), characterLimit);
                }
                remainingCharacters -= characters;
                return ReadText(bytes, offset, length);
            default:
                throw new NotSupportedException($"Crystal saved field type {(int)slot.Type} is unsupported.");
        }
    }

    private static decimal ReadCurrency(double scaled) {
        const double int64UpperBound = 9223372036854775808d;
        if (scaled >= long.MinValue && scaled < int64UpperBound && scaled == Math.Truncate(scaled)) return (long)scaled / 100m;

        // In the fractional profile the double stores hundredths of the monetary value. The
        // nearest hundredth of a cent must round back to the same binary value or an adjacent one.
        // Below 2^44 the adjacent rounding intervals for two different amounts cannot overlap.
        if (Math.Abs(scaled) < (1L << 44)) {
            long units = (long)Math.Round(scaled * 100);
            double restored = units / 100d;
            long distance = Math.Abs(BitConverter.DoubleToInt64Bits(Math.Abs(scaled)) -
                BitConverter.DoubleToInt64Bits(Math.Abs(restored)));
            if (units != 0 && distance <= 1) return units / 10000m;
        }
        throw new NotSupportedException("The Crystal saved value is outside the qualified Currency precision.");
    }

    private static int ReadInt32(byte[] bytes, int offset) => OfficeLegacyImportBuffer.ReadInt32(bytes, offset);

    private static void WriteInt32(byte[] bytes, int offset, int value) {
        for (int i = 0; i < 4; i++) bytes[offset + i] = (byte)(value >> (i * 8));
    }
}
