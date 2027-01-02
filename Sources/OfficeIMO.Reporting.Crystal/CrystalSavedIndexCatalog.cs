using System.Globalization;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the database field references and index batches declared by DataSourceManager.</summary>
internal sealed partial class CrystalSavedIndexCatalog {
    private const ushort CatalogSchema = 0x0701;
    internal const int CurrencyMirrorTailWidth = sizeof(double) + sizeof(int);
    private readonly byte[]? _currencyMirrorDefinition;

    private CrystalSavedIndexCatalog(List<Field> fields, int streamId, int recordWidth, int recordCount, int presenceBytes,
        Batch[] batches, byte[]? currencyMirrorDefinition, FormulaCacheLayout? formulaCache) {
        Fields = fields;
        StreamId = streamId;
        RecordWidth = recordWidth;
        RecordCount = recordCount;
        PresenceBytes = presenceBytes;
        Batches = batches;
        _currencyMirrorDefinition = currencyMirrorDefinition;
        FormulaCache = formulaCache;
    }

    internal IReadOnlyList<Field> Fields { get; }
    internal int StreamId { get; }
    internal int RecordWidth { get; }
    internal int RecordCount { get; }
    internal int PresenceBytes { get; }
    internal IReadOnlyList<Batch> Batches { get; }
    internal FormulaCacheLayout? FormulaCache { get; }
    internal MemoLayout? Memo { get; private init; }
    internal string RecordsName => StreamName("SavedRecordsStream ", StreamId);
    internal string? FormulasName => FormulaCache is { } formula ? StreamName("FormulaRecordsStream ", formula.StreamId) : null;
    internal string? MemosName => Memo is { } memo ? StreamName("MemoValuesStream ", memo.StreamId) : null;
    internal long RecordsLength => End(Batches) + (Memo?.Lookup.Length ?? 0);

    private static string StreamName(string prefix, int id) => prefix + id.ToString(CultureInfo.InvariantCulture) + "l";

    private static long End(IReadOnlyList<Batch> batches) {
        var last = batches[batches.Count - 1];
        return (long)last.Offset + last.Length;
    }

    internal bool CanContainCurrencyMirror => _currencyMirrorDefinition is not null;

    internal static CrystalSavedIndexCatalog Read(byte[] definition, byte[] catalog, LegacyImportLimits limits,
        CancellationToken cancellationToken) =>
        ReadOptional(definition, catalog, limits, cancellationToken)
        ?? throw new ReportException("CRYSTAL_SAVED_DATA_MISSING", "DataSourceManager", "The report has no saved records.");

    internal static CrystalSavedIndexCatalog? ReadOptional(byte[] definition, byte[] catalog, LegacyImportLimits limits,
        CancellationToken cancellationToken, IReadOnlyList<CrystalDatabaseField>? declarations = null, Action<int>? unknown = null) {
        var definitions = declarations ?? CrystalDatabaseField.ReadDeclarations(definition, limits, cancellationToken);
        var fields = new List<Field>();
        int memoFields = 0;
        bool sequential = true;
        var names = new HashSet<string>(StringComparer.Ordinal);
        CrystalRecordReader? structure = null;
        int opening = -1;
        int closing = -1;
        var reader = new CrystalRecordReader(catalog);
        int remainingCharacters = limits.MaxTextCharacters;
        while (reader.Remaining != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            int offset = reader.Position;
            var record = reader.ReadRecord(out ushort type, out ushort? schema);
            if (type != 0x0007 && type != 0x002d) {
                // Opening and closing records are accounted for by IsEmptyManager
                // only when it validates the complete empty-directory profile.
                if (type == 1 && offset == 0) opening = offset;
                else if (type == 2 && reader.Remaining == 0) closing = offset;
                else if (!IsManagerMetadata(type, schema, record.Remaining)) unknown?.Invoke(offset);
                continue;
            }
            if (schema != CatalogSchema) throw new NotSupportedException("The Crystal saved-data catalog schema is unsupported.");
            if (type == 0x002d) {
                if (structure != null) throw new InvalidDataException("The Crystal saved-data index has multiple directories.");
                structure = record;
                continue;
            }
            if (fields.Count == limits.MaxItems) {
                throw OfficeInspectionLimit.Exceeded("crystal-saved-data", nameof(limits.MaxItems), limits.MaxItems);
            }
            var field = ReadField(record, definitions, limits.MaxTextCharacters, ref remainingCharacters, fields.Count, memoFields, ref sequential, unknown);
            if (field.Type is CrystalSavedFieldType.Memo or CrystalSavedFieldType.Picture) memoFields++;
            if (!names.Add(field.Name) || (fields.Count != 0 && fields[fields.Count - 1].Offset >= field.Offset)) {
                throw new InvalidDataException("Crystal saved fields have duplicate names or overlapping offsets.");
            }
            fields.Add(field);
        }

        if (fields.Count == 0 && IsEmptyManager(catalog, structure, cancellationToken)) return null;
        if (structure == null || fields.Count == 0) {
            throw new InvalidDataException("The Crystal saved-data index has no directory or inline fields.");
        }
        if (memoFields > 0 && (!sequential || memoFields > 2 || fields.Count != definitions.Count)) {
            throw new NotSupportedException("The saved memo profile requires one or two memo fields and sequential field declarations.");
        }
        if (fields.Any(field => field.IsApplicationPicture)) {
            ValidateSavedPicture(definition, fields, memoFields, limits, cancellationToken);
        }
        return ReadBatches(structure, fields, definition, limits, cancellationToken, memoFields, unknown);
    }

    // A report saved without rows can retain a complete but empty manager. Distinguish it
    // from a truncated catalog. A populated or malformed directory must still fail closed.
    private static bool IsEmptyManager(byte[] catalog, CrystalRecordReader? directory, CancellationToken token) {
        var reader = new CrystalRecordReader(catalog);
        if (reader.Remaining == 0) return false;
        var start = reader.ReadRecord(out ushort tag, out ushort? schema);
        if (tag != 1 || schema != CatalogSchema || start.Remaining != 4) return false;
        if (directory is null) {
            if (!start.Matches(new byte[4]) || reader.Remaining == 0) return false;
            var end = reader.ReadRecord(out tag, out schema);
            return tag == 2 && schema == CatalogSchema && end.Remaining == 0 && reader.Remaining == 0;
        }
        if (start.ReadUInt16() != 1 || start.ReadUInt16() > 1 || directory.Remaining != 124) return false;
        // Width four, no formula width, rows, stream IDs, spans or batches. The four
        // directory types are 0x0900 and the two empty supplemental descriptors are 0x0800.
        if (directory.ReadUInt16() != 4 || !directory.Consume(new byte[8])
            || !directory.Consume([0, 1, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0])) return false;
        for (int i = 0; i < 4; i++) {
            if (directory.ReadSignedInt32() != 0 || directory.ReadUInt16() != 0x0900) return false;
        }
        if (!directory.Matches([.. new byte[54], 8, .. new byte[13], 8, .. new byte[9]])) return false;
        bool foundDirectory = false;
        while (reader.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = reader.ReadRecord(out tag, out schema);
            if (tag == 2) return foundDirectory && schema == CatalogSchema && record.Remaining == 0 && reader.Remaining == 0;
            if (tag == 0x002d) {
                // ReadOptional already checked uniqueness, schema and the entire directory payload.
                foundDirectory = true;
                continue;
            }
            if (!IsEmptyManagerMetadata(tag, schema, record.Remaining, foundDirectory)) return false;
        }
        return false;
    }

    // The same descriptors surround the directory of a report with rows. It also names the source tables
    // and can hold several parameter scopes and a longer map of the cached columns.
    private static bool IsManagerMetadata(ushort tag, ushort? schema, int size) =>
        IsEmptyManagerMetadata(tag, schema, size, afterDirectory: false) || IsEmptyManagerMetadata(tag, schema, size, afterDirectory: true)
        || (tag, schema, size) is (0x0023, CatalogSchema, > 5) or (0x0030, CatalogSchema, 20) or (0x005f, 0x0801, > 26);

    // Only the known source, column and prompt descriptors may surround a zero-row
    // directory. In particular a batch, a second opening, or an unknown schema is not metadata.
    private static bool IsEmptyManagerMetadata(ushort tag, ushort? schema, int size, bool afterDirectory) {
        if (afterDirectory) {
            return (tag, schema, size) switch {
                (0x006e, CatalogSchema, 4) or (0x0073, CatalogSchema, 37 or 42) or (0x0037, CatalogSchema, 7)
                    or (0x005f, 0x0801, 26) or (0x007a, CatalogSchema, 104) => true,
                (0x006f or 0x002e or 0x0038 or 0x002f or 0x0004, CatalogSchema, 0) => true,
                _ => false
            };
        }
        return (tag, schema, size) switch {
            (0x0003, CatalogSchema, 6) or (0x0005, 0x0702, > 0) or (0x0008 or 0x0017, CatalogSchema, > 0) => true,
            (0x000b or 0x000d or 0x000f or 0x0011 or 0x0075 or 0x0013 or 0x0016 or 0x003d or 0x0019 or 0x001e
                or 0x0022 or 0x0025 or 0x0028 or 0x0084 or 0x002c, CatalogSchema, 2) => true,
            (0x000c or 0x000e or 0x0010 or 0x0012 or 0x0076 or 0x0015 or 0x0018 or 0x003e or 0x001a or 0x001f
                or 0x0024 or 0x0027 or 0x002a or 0x0085 or 0x000a or 0x0033, CatalogSchema, 0) => true,
            (0x0009, CatalogSchema, 1) or (0x0036, CatalogSchema, 3) or (0x002b, 0x0900, > 0)
                or (0x0030, CatalogSchema, 16) or (0x0031, 0x0702, > 0) or (0x0077, CatalogSchema, 4) => true,
            _ => false
        };
    }

    private static Field ReadField(CrystalRecordReader record, IReadOnlyList<CrystalDatabaseField> definitions,
        int characterLimit, ref int remainingCharacters, int position, int memoFields, ref bool sequential, Action<int>? unknown) {
        var (name, pool, index, inlineOrdinal, offset) = ReadFieldHeader(record, characterLimit, ref remainingCharacters, unknown);
        sequential &= index == position;
        if (pool != 0 || index >= definitions.Count || inlineOrdinal != (definitions[index].Type is CrystalSavedFieldType.Memo or CrystalSavedFieldType.Picture
                ? ushort.MaxValue : index - memoFields)) {
            throw new NotSupportedException("The Crystal saved-data catalog contains a non-inline database field.");
        }
        var definition = definitions[index];
        if (!definition.MatchesQualifiedName(name)) {
            throw new InvalidDataException("A Crystal saved field does not match its declared database field.");
        }
        return new Field(name, offset, index, definition.Type, definition.FixedStringWidth, definition.RequiresSavedStringBoundary);
    }

    private static (string Name, int Pool, int Index, int InlineOrdinal, int Offset) ReadFieldHeader(CrystalRecordReader record,
        int characterLimit, ref int remainingCharacters, Action<int>? unknown = null) {
        var header = record.ReadRecord(0x0041, CatalogSchema);
        var reference = header.ReadRecord(0x0040, CatalogSchema);
        string name = reference.ReadName(characterLimit, ref remainingCharacters);
        int pool = reference.ReadNarrow();
        int index = reference.ReadUInt16();
        int inlineOrdinal = reference.ReadUInt16();
        // The reference and the header repeat the position of the field.
        if (reference.Remaining != 0) {
            int repeated = reference.Position;
            if (reference.Remaining != 5 || reference.ReadInt32() != index || reference.ReadNarrow() != pool) unknown?.Invoke(repeated);
        }
        int position = header.ReadUInt16();
        if (position != 0 && position != inlineOrdinal) unknown?.Invoke(header.Position - 2);
        int offset = header.ReadUInt16();
        if (header.Remaining != 0 && !header.Matches([0, 0])) unknown?.Invoke(header.Position);
        if (record.Remaining != 0 && !record.Matches([0, 0])) unknown?.Invoke(record.Position);
        return (name, pool, index, inlineOrdinal, offset);
    }

    private static int BatchCapacity(int width, bool picture) => picture ? Math.Min(1000, 1048576 / width) : 1000;

    internal static void ValidateUnsupportedLayout(byte[] definition, byte[] catalog, LegacyImportLimits limits, CancellationToken token) {
        // Check the common framing before a pushed load sets the cached layout aside.
        // Unsupported directories can group main and supplemental entries differently.
        var reader = new CrystalRecordReader(catalog);
        CrystalRecordReader? directory = null;
        var declarations = CrystalDatabaseField.ReadDeclarations(definition, limits, token);
        bool hasPicture = false;
        int fieldCount = 0;
        int remainingCharacters = limits.MaxTextCharacters;
        while (reader.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = reader.ReadRecord(out ushort tag, out ushort? schema);
            if (tag is not (0x0007 or 0x002d)) continue;
            if (schema != CatalogSchema) throw new NotSupportedException("The Crystal saved-data catalog schema is unsupported.");
            if (tag == 0x002d) {
                if (directory is not null) throw new InvalidDataException("The Crystal saved-data index has multiple directories.");
                directory = record;
                continue;
            }
            if (fieldCount == limits.MaxItems) {
                throw OfficeInspectionLimit.Exceeded("crystal-saved-data", nameof(limits.MaxItems), limits.MaxItems);
            }
            var header = ReadFieldHeader(record, limits.MaxTextCharacters, ref remainingCharacters);
            hasPicture |= header.Pool == 0 && header.Index < declarations.Count
                && declarations[header.Index].Type == CrystalSavedFieldType.Picture;
            fieldCount++;
        }
        if (directory is null || fieldCount == 0) {
            throw new InvalidDataException("The Crystal saved-data index has no directory or inline fields.");
        }
        int width = directory.ReadUInt16();
        if (width == 0) throw new InvalidDataException("The Crystal saved-data index has no record width.");
        directory.Skip(4);
        int count = directory.ReadInt32();
        if ((long)count * fieldCount > limits.MaxItems) {
            throw OfficeInspectionLimit.Exceeded("crystal-saved-data", nameof(limits.MaxItems), limits.MaxItems);
        }
        // Options, four stream references and a reserved word precede the stream spans.
        directory.Skip(12 + 4 * 6 + 2);
        var spans = new int[4];
        for (int stream = 0; stream < spans.Length; stream++) {
            directory.Skip(sizeof(int));
            spans[stream] = directory.ReadInt32();
        }
        directory.Skip(2 * sizeof(int));
        int[] batchCounts = [directory.ReadUInt16(), directory.ReadUInt16(), directory.ReadUInt16(), directory.ReadUInt16()];
        int capacity = BatchCapacity(width, hasPicture);
        long rowBatchCount = (count + (long)capacity - 1) / capacity;
        if (batchCounts[0] < rowBatchCount) {
            throw new InvalidDataException("The Crystal saved-data index has too few row batches for the declared row count.");
        }
        for (int stream = 0; stream < spans.Length; stream++) {
            int position = 0;
            for (int index = 0; index < batchCounts[stream]; index++) {
                token.ThrowIfCancellationRequested();
                var batch = directory.ReadRecord(0x006d, 0x0800);
                int rows = batch.ReadInt32();
                int packedWidth = batch.ReadInt32();
                int offset = batch.ReadInt32();
                int length = batch.ReadInt32();
                if (offset != position || length < 1 || length > spans[stream] - position) {
                    throw new InvalidDataException("The Crystal saved index has invalid batch bounds.");
                }
                if (stream == 0 && index < rowBatchCount &&
                    (rows != Math.Min(capacity, count - index * capacity) || packedWidth < 1 || packedWidth > width)) {
                    throw new InvalidDataException("The Crystal saved index has invalid row batch metadata.");
                }
                batch.Skip(batch.ReadUInt16() * sizeof(int));
                position += length;
            }
            if (batchCounts[stream] > 0 && position != spans[stream]) {
                throw new InvalidDataException("The Crystal saved index batches do not cover the declared stream span.");
            }
        }
    }

    internal void CheckCellCount(int remainingItems) => CheckCellCount(RecordCount, Fields.Count, remainingItems);

    private static void CheckCellCount(int records, int columns, int remainingItems) {
        if ((long)records * columns > remainingItems)
            throw OfficeInspectionLimit.Exceeded("crystal-saved-data", nameof(LegacyImportLimits.MaxItems), remainingItems);
    }

    private static CrystalSavedIndexCatalog ReadBatches(CrystalRecordReader structure, List<Field> fields, byte[] definition,
        LegacyImportLimits limits, CancellationToken cancellationToken, int memoFields, Action<int>? unknown) {
        int width = structure.ReadUInt16();
        int memoWidth = structure.ReadUInt16();
        int formulaWidth = structure.ReadUInt16();
        if (memoWidth != memoFields) throw new NotSupportedException("The saved memo field count is inconsistent.");
        int count = structure.ReadInt32();
        CheckCellCount(count, fields.Count, limits.MaxItems);
        int presenceBytes = fields.Count <= 8 ? 1 : fields.Count / 8 + 1;
        if (fields[0].Offset < presenceBytes || fields[fields.Count - 1].Offset >= width) {
            throw new InvalidDataException("The Crystal saved field layout exceeds its persistent record width.");
        }
        if (fields.Count > 8 && fields[0].Offset != presenceBytes) {
            throw new NotSupportedException("The Crystal saved record has an unqualified field-presence bitmap width.");
        }
        bool picture = fields.Any(field => field.IsApplicationPicture);
        var last = fields[fields.Count - 1];
        if (picture && (last.Offset + last.FixedStringWidth + sizeof(int) != width
            || fields[11].Offset + sizeof(int) != last.Offset)) {
            throw new InvalidDataException("Invalid saved picture record width.");
        }
        // Wide picture rows split at one MiB of unpacked records. The on-disk
        // batch header still records the normal capacity of 1,000 rows.
        int capacity = BatchCapacity(width, picture);
        int expectedBatches = (int)((count + (long)capacity - 1) / capacity);
        var (streamId, batchBytes, batchCount, formulaDirectory, memoDirectory) =
            ReadBatchDirectory(structure, formulaWidth, memoFields, picture ? expectedBatches : 1, unknown);
        if (picture && formulaDirectory is not null) throw new NotSupportedException("Saved pictures with a formula cache are unsupported.");
        if (memoDirectory is not null && (count < 1 || count > MemoCapacity(memoFields) || fields[0].Offset != presenceBytes)) {
            throw new NotSupportedException("The saved memo profile requires a single lookup batch with a standard presence bitmap.");
        }
        if (count < 1 || batchCount != expectedBatches) {
            throw new InvalidDataException("The declared count of Crystal index batches disagrees with the saved row count.");
        }

        var batches = new Batch[batchCount];
        int bytePosition = 0;
        int rowPosition = 0;
        int columnCount = fields.Count(field => field.Type == CrystalSavedFieldType.String) * 3;
        bool unqualifiedColumnLayout = false;
        for (int i = 0; i < batches.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            var record = structure.ReadRecord(0x006d, 0x0800);
            int rows = record.ReadInt32();
            int packedWidth = record.ReadInt32();
            int offset = record.ReadInt32();
            int length = record.ReadInt32();
            if (rows != Math.Min(capacity, count - rowPosition) || offset != bytePosition || length < 1
                || length > batchBytes - bytePosition || packedWidth < presenceBytes || packedWidth > width) {
                throw new InvalidDataException("The Crystal saved index has invalid batch bounds or column metadata.");
            }
            int storedColumnCount = record.ReadUInt16();
            int[] columns;
            if (storedColumnCount == columnCount) {
                columns = new int[columnCount];
                for (int column = 0; column < columns.Length; column++) columns[column] = record.ReadInt32();
                unqualifiedColumnLayout |= !MatchesExtendedStringBoundaries(fields, width, columns);
            } else {
                // Both single-byte and wide presence maps can omit strings stored at full width.
                // Reconstruct only from a complete directory with independently validated boundaries.
                var sparse = ReadSparseStringDirectory(record, fields, width, packedWidth, storedColumnCount, columnCount);
                if (sparse is null && fields.Count <= 8) {
                    throw new InvalidDataException("The Crystal saved index has invalid batch bounds or column metadata.");
                }
                columns = sparse ?? Array.Empty<int>();
                unqualifiedColumnLayout |= columns.Length == 0;
            }
            if (memoDirectory is not null && storedColumnCount == columnCount && !record.Matches(new byte[10])) {
                throw new InvalidDataException("A saved memo row batch has extra column metadata.");
            }
            if (unknown is not null && record.Remaining != 0) {
                int extra = record.Position;
                if (!record.Matches(new byte[10])) unknown(extra);
            }
            batches[i] = new Batch(rows, packedWidth, offset, length, columns);
            bytePosition += length;
            rowPosition += rows;
        }
        Batch? lookup = null;
        if (memoDirectory is not null) {
            lookup = ReadMemoBatch(structure, count, memoFields * MemoEntryWidth, bytePosition, batchBytes);
            bytePosition += lookup.Length;
        }
        if (bytePosition != batchBytes || rowPosition != count) {
            throw new InvalidDataException("The Crystal saved index batches do not cover the declared stream span.");
        }
        if (unqualifiedColumnLayout) {
            throw new NotSupportedException("The Crystal wide saved index uses an unqualified packed column metadata layout.");
        }
        var formulaCache = formulaDirectory is { } formula
            ? ReadFormulaCache(structure, formula, batches, cancellationToken) : null;
        MemoLayout? memo = memoDirectory is null ? null : new MemoLayout(memoDirectory.StreamId, memoFields, lookup!,
            ReadMemoBatch(structure, count, 0, 0, memoDirectory.Length).Length);
        bool supplemental = formulaCache is not null || memo is not null;
        if (supplemental || unknown is not null && structure.Remaining != 0) {
            int tail = structure.Position;
            byte[] emptyTrailingEntry = [0, 0, 0, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0];
            if (!structure.Consume(emptyTrailingEntry) || !structure.Matches(emptyTrailingEntry)) {
                if (supplemental) throw new InvalidDataException("The Crystal supplemental cache does not match the saved index directory.");
                unknown?.Invoke(tail);
            }
        }
        return new CrystalSavedIndexCatalog(fields, streamId, width, count, presenceBytes, batches,
            memo is null && HasCurrencyMirrorTail(fields, width) ? definition : null, formulaCache) { Memo = memo };
    }

    private static (int StreamId, int Length, int Count, FormulaCacheDirectory? Formula, MemoDirectory? Memo) ReadBatchDirectory(
        CrystalRecordReader structure, int formulaWidth, int memoFields, int rowBatches, Action<int>? unknown) {
        int options = structure.Position;
        byte[] flags = structure.ReadBytes(12);
        if (flags.Any(value => value != 0) && !flags.SequenceEqual(new byte[] { 0, 1, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0 })) unknown?.Invoke(options);
        int descriptors = structure.Position;
        int streamId = structure.ReadInt32();
        int primaryType = structure.ReadUInt16();
        int memoStream = structure.ReadSignedInt32();
        int memoType = structure.ReadUInt16();
        int formulaStream = structure.ReadSignedInt32();
        int formulaType = structure.ReadUInt16();
        int otherStream = structure.ReadSignedInt32();
        int otherType = structure.ReadUInt16();
        int reserved = structure.ReadUInt16();
        int primaryStart = structure.ReadSignedInt32();
        int length = structure.ReadInt32();
        int formulaStart = structure.ReadSignedInt32();
        int formulaLength = structure.ReadSignedInt32();
        bool unusedSpans = structure.ReadBytes(12).All(value => value == 0);
        int memoLength = structure.ReadSignedInt32();
        unusedSpans &= structure.ReadBytes(8).All(value => value == 0);
        int count = structure.ReadUInt16();
        int formulaCount = structure.ReadUInt16();
        int memoCount = structure.ReadUInt16();
        int otherCount = structure.ReadUInt16();
        if (memoFields != 0) {
            if (count != rowBatches + 1 || streamId <= 0 || memoStream <= 0 || memoStream == streamId || memoLength <= 0
                || memoCount != 0 || otherCount != 1 || otherStream != 0 || !unusedSpans || reserved != 0
                || primaryStart != 0 || formulaStart != 0
                || (primaryType, memoType, formulaType, otherType) != (0x0900, 0x0900, 0x0900, 0x0900)
                || (formulaCount == 0 ? formulaWidth != 0 || formulaStream != 0 || formulaLength != 0
                    : formulaCount != 1 || formulaWidth <= 0 || formulaStream <= 0 || formulaLength <= 0
                        || formulaStream == streamId || formulaStream == memoStream)) {
                throw new NotSupportedException("Unsupported Crystal memo stream directory.");
            }
            return (streamId, length, rowBatches, formulaCount == 0 ? null : new FormulaCacheDirectory(formulaStream, formulaWidth, formulaLength),
                new MemoDirectory(memoStream, memoLength));
        }
        if (formulaCount == 0 && memoCount == 0 && otherCount == 0) {
            // Some one-stream directories retain a stale span after clearing the stream identifier.
            // These spans need no cached values, but inspection must list unaccounted descriptors.
            if (streamId <= 0 || memoStream != 0 || memoLength != 0 || formulaStream != 0 || otherStream != 0 ||
                formulaWidth != 0 || reserved != 0 || primaryStart != 0 || formulaStart != 0 || formulaLength < 0 ||
                !unusedSpans || (primaryType, memoType, formulaType, otherType) is not ((0, 0, 0, 0) or (0x0900, 0x0900, 0x0900, 0x0900)))
                unknown?.Invoke(descriptors);
            if (memoStream > 0 && memoLength > 0) {
                throw new InvalidDataException("The Crystal saved index declares a memo stream length without any batches.");
            }
            if (formulaStream > 0 && formulaLength > 0) {
                throw new InvalidDataException("The Crystal saved index declares a formula cache length without any batches.");
            }
            return (streamId, length, count, null, null);
        }
        if (formulaCount != count || memoCount != 0 || otherCount != 0 || formulaWidth is <= 0 or > ushort.MaxValue
            || formulaStream <= 0 || formulaStream == streamId || memoStream != 0 || otherStream != 0
            || (primaryType, memoType, formulaType, otherType) != (0x0900, 0x0900, 0x0900, 0x0900)
            || reserved != 0 || primaryStart != 0 || formulaStart != 0 || formulaLength <= 0 || !unusedSpans || memoLength != 0) {
            throw new NotSupportedException("Crystal memo and supplemental saved-data batches are unsupported.");
        }
        return (streamId, length, count, new FormulaCacheDirectory(formulaStream, formulaWidth, formulaLength), null);
    }

    private static FormulaCacheLayout ReadFormulaCache(CrystalRecordReader directory, FormulaCacheDirectory formula,
        IReadOnlyList<Batch> primary, CancellationToken token) {
        var batches = new Batch[primary.Count];
        int position = 0;
        for (int i = 0; i < batches.Length; i++) {
            token.ThrowIfCancellationRequested();
            var record = directory.ReadRecord(0x006d, 0x0800);
            int rows = record.ReadInt32();
            int width = record.ReadInt32();
            int offset = record.ReadInt32();
            int length = record.ReadInt32();
            if (rows != primary[i].Rows || width < 1 || width > formula.Width
                || offset != position || length < 1 || length > formula.Length - position) {
                throw new InvalidDataException("The Crystal formula cache has invalid batch bounds.");
            }
            int columnEntries = record.ReadUInt16();
            int removed = 0;
            int priorEnd = 1;
            if (columnEntries % 3 != 0) throw new InvalidDataException("The Crystal formula cache has invalid string columns.");
            for (int column = 0; column < columnEntries; column += 3) {
                token.ThrowIfCancellationRequested();
                int originalEnd = record.ReadInt32();
                int followingWidth = record.ReadInt32();
                int packedEnd = record.ReadInt32();
                if (packedEnd <= priorEnd || originalEnd < packedEnd || (originalEnd - packedEnd) % 2 != 0
                    || originalEnd > formula.Width - removed || followingWidth != formula.Width - removed - originalEnd) {
                    throw new InvalidDataException("The Crystal formula cache has invalid string columns.");
                }
                removed += originalEnd - packedEnd;
                priorEnd = packedEnd;
            }
            if (formula.Width - removed != width || !record.Matches(new byte[10])) {
                throw new InvalidDataException("The Crystal formula cache has invalid packed batch metadata.");
            }
            batches[i] = new Batch(rows, width, offset, length, []);
            position += length;
        }
        if (position != formula.Length) {
            throw new InvalidDataException("The Crystal formula cache does not match the saved index directory.");
        }
        return new FormulaCacheLayout(formula.StreamId, formula.Width, batches);
    }

    private sealed record FormulaCacheDirectory(int StreamId, int Width, int Length);
    internal sealed record FormulaCacheLayout(int StreamId, int Width, IReadOnlyList<Batch> Batches) {
        internal long Length => End(Batches);
    }

    private static bool HasCurrencyMirrorTail(List<Field> fields, int recordWidth) {
        // The extra projection uses the next bit in the existing one-byte presence field. Its eight bytes
        // precede the four-byte row suffix and do not have a database field entry in the catalog.
        if (fields.Count >= 8 || fields[0].Offset != 1) return false;
        var last = fields[fields.Count - 1];
        int lastWidth = last.Type switch {
            CrystalSavedFieldType.String => last.FixedStringWidth,
            CrystalSavedFieldType.Int16 => sizeof(short),
            CrystalSavedFieldType.Int32 or CrystalSavedFieldType.Date => sizeof(int),
            CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency or CrystalSavedFieldType.DateTime => sizeof(double),
            _ => 0
        };
        return lastWidth > 0 && last.Offset + lastWidth + CurrencyMirrorTailWidth == recordWidth;
    }

    internal int? FindMirroredCurrencyField(LegacyImportLimits limits, CancellationToken token) {
        if (_currencyMirrorDefinition is not { } definition) return null;
        int remainingCharacters = limits.MaxTextCharacters;
        string? source = null;
        var reader = new CrystalRecordReader(definition);
        while (reader.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = reader.ReadRecord(out ushort tag, out ushort? schema);
            if (tag != CrystalSqlExpressionDeclaration.Tag) continue;
            if (schema != 0x0700) return null;
            string? projected;
            try {
                projected = CrystalSqlExpressionDeclaration.Read(record, limits.MaxTextCharacters, ref remainingCharacters).ProjectedCurrency;
            } catch (NotSupportedException) {
                return null;
            }
            if (projected is null) continue;
            if (source is not null && source != projected) return null;
            source = projected;
        }
        for (int i = 0; i < Fields.Count; i++) {
            if (Fields[i].Type == CrystalSavedFieldType.Currency && Fields[i].Name == source) return i;
        }
        return null;
    }

    // An extended declaration is qualified only when its unpacked end matches the declared end after earlier compaction.
    private static bool MatchesExtendedStringBoundaries(List<Field> fields, int width, int[] columns) {
        int compactedBytes = 0;
        int triple = 0;
        foreach (var field in fields) {
            if (field.Type != CrystalSavedFieldType.String) continue;
            int declaredEnd = field.Offset + field.FixedStringWidth;
            if (field.RequiresSavedStringBoundary
                && (columns[triple] != declaredEnd - compactedBytes || columns[triple + 1] != width - declaredEnd)) {
                return false;
            }
            compactedBytes += columns[triple] - columns[triple + 2];
            triple += 3;
        }
        return true;
    }

    private static int[]? ReadSparseStringDirectory(CrystalRecordReader record, List<Field> fields, int width,
        int packedWidth, int storedColumnCount, int columnCount) {
        int metadataBytes = storedColumnCount * sizeof(int);
        // An empty directory means that every string kept its full declared width.
        if (storedColumnCount >= columnCount || storedColumnCount % 3 != 0
            || record.Remaining != metadataBytes + 10
            || fields.Any(field => field.Type == CrystalSavedFieldType.String && field.FixedStringWidth == 0)) {
            record.Skip(metadataBytes);
            return null;
        }

        var stored = new int[storedColumnCount];
        for (int column = 0; column < stored.Length; column++) stored[column] = record.ReadSignedInt32();
        if (!record.Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, 0])) return null;

        var columns = new int[columnCount];
        int input = 0, output = 0, compactedBytes = 0;
        for (int index = 0; index < fields.Count; index++) {
            var field = fields[index];
            if (field.Type != CrystalSavedFieldType.String) continue;
            int declaredEnd = field.Offset + field.FixedStringWidth;
            int unpackedEnd = declaredEnd - compactedBytes;
            int suffixWidth = width - declaredEnd;
            int slotEnd = index + 1 == fields.Count ? width : fields[index + 1].Offset;
            bool hasBoundary = input < stored.Length && stored[input + 1] == suffixWidth;
            // An extended declaration is qualified only by a matching, in-bounds directory entry.
            if (field.RequiresSavedStringBoundary && (!hasBoundary || declaredEnd > slotEnd || stored[input] != unpackedEnd)) {
                return null;
            }
            if (declaredEnd > slotEnd) {
                throw new InvalidDataException("A Crystal saved string exceeds its declared field slot.");
            }

            int packedEnd = unpackedEnd;
            // The second word gives the original suffix width and identifies which string this triple compacts.
            if (hasBoundary) {
                packedEnd = stored[input + 2];
                int packedStart = field.Offset - compactedBytes;
                if (stored[input] != unpackedEnd || packedEnd <= packedStart || packedEnd > unpackedEnd || (packedEnd - packedStart) % 2 != 0) {
                    throw new InvalidDataException("A Crystal saved string has invalid packed boundaries.");
                }
                compactedBytes += unpackedEnd - packedEnd;
                input += 3;
            }

            columns[output++] = unpackedEnd;
            columns[output++] = suffixWidth;
            columns[output++] = packedEnd;
        }
        if (input != stored.Length) throw new InvalidDataException("Crystal saved string metadata does not match the declared field boundaries.");
        if (width - compactedBytes != packedWidth) {
            throw new InvalidDataException("The compacted Crystal field widths disagree with the saved batch stride.");
        }
        return columns;
    }

    internal sealed class Field : CrystalDatabaseField {
        internal Field(string name, int offset, int declarationIndex, CrystalSavedFieldType type, int fixedStringWidth,
            bool requiresSavedStringBoundary) : base(name, type, fixedStringWidth, requiresSavedStringBoundary) {
            Offset = offset;
            DeclarationIndex = declarationIndex;
            IsApplicationPicture = type == CrystalSavedFieldType.Picture;
        }
        internal int Offset { get; }
        internal int DeclarationIndex { get; }
    }

    internal sealed class Batch {
        internal Batch(int rows, int width, int offset, int length, int[] columns) =>
            (Rows, Width, Offset, Length, Columns) = (rows, width, offset, length, columns);
        internal int Rows { get; }
        internal int Width { get; }
        internal int Offset { get; }
        internal int Length { get; }
        internal int[] Columns { get; }
    }
}

internal enum CrystalSavedFieldType {
    // Formula-only clock values have no inferred binary field identifier.
    Time = -1,
    Int16 = 2,
    Int32 = 4,
    Number = 6,
    Currency = 7,
    Boolean = 8,
    Date = 9,
    String = 11,
    Memo = 13,
    Picture = 14,
    DateTime = 15
}
