namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the inline field references and index batches declared by DataSourceManager.</summary>
internal sealed class CrystalSavedIndexCatalog {
    private const ushort CatalogSchema = 0x0701;

    private CrystalSavedIndexCatalog(List<Field> fields, int streamId, int recordWidth, int recordCount, Batch[] batches) {
        Fields = fields;
        StreamId = streamId;
        RecordWidth = recordWidth;
        RecordCount = recordCount;
        Batches = batches;
    }

    internal IReadOnlyList<Field> Fields { get; }
    internal int StreamId { get; }
    internal int RecordWidth { get; }
    internal int RecordCount { get; }
    internal IReadOnlyList<Batch> Batches { get; }

    internal static CrystalSavedIndexCatalog Read(byte[] definition, byte[] catalog, OfficeLegacyImportLimits limits,
        CancellationToken cancellationToken) {
        var definitions = ReadFieldDefinitions(definition, limits, cancellationToken);
        var fields = new List<Field>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        CrystalRecordReader? structure = null;
        var reader = new CrystalRecordReader(catalog);
        int remainingCharacters = limits.MaxTextCharacters;
        while (reader.Remaining != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            var record = reader.ReadRecord(out ushort type, out ushort? schema);
            if (type != 0x0007 && type != 0x002d) continue;
            if (schema != CatalogSchema) throw new NotSupportedException("The Crystal saved-data catalog schema is unsupported.");
            if (type == 0x002d) {
                if (structure != null) throw new InvalidDataException("The Crystal saved-data index has multiple directories.");
                structure = record;
                continue;
            }
            if (fields.Count == 8) {
                throw new NotSupportedException("The Crystal saved-data index supports up to eight inline fields in this profile.");
            }
            var field = ReadField(record, definitions, limits.MaxTextCharacters, ref remainingCharacters);
            if (!names.Add(field.Name) || (fields.Count != 0 && fields[fields.Count - 1].Offset >= field.Offset)) {
                throw new InvalidDataException("Crystal saved fields have duplicate names or overlapping offsets.");
            }
            fields.Add(field);
        }

        if (structure == null || fields.Count == 0) {
            throw new InvalidDataException("The Crystal saved-data index has no directory or inline fields.");
        }
        return ReadBatches(structure, fields, limits, cancellationToken);
    }

    private static List<(string Name, CrystalSavedFieldType Type)> ReadFieldDefinitions(byte[] definition, OfficeLegacyImportLimits limits,
        CancellationToken cancellationToken) {
        var fields = new List<(string Name, CrystalSavedFieldType Type)>();
        var reader = new CrystalRecordReader(definition);
        int remainingCharacters = limits.MaxTextCharacters;
        while (reader.Remaining != 0) {
            cancellationToken.ThrowIfCancellationRequested();
            var record = reader.ReadRecord(out ushort type, out ushort? schema);
            if (type != 0x0073) continue;
            if (schema != 0x0700) throw new NotSupportedException("The Crystal database field schema is unsupported.");
            var value = record.ReadRecord(0x0072, 0x0700).ReadRecord(0x0071, 0x0700);
            string name = value.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            fields.Add((name, (CrystalSavedFieldType)value.ReadNarrow()));
        }
        return fields;
    }

    private static Field ReadField(CrystalRecordReader record, List<(string Name, CrystalSavedFieldType Type)> definitions,
        int characterLimit, ref int remainingCharacters) {
        var header = record.ReadRecord(0x0041, CatalogSchema);
        var reference = header.ReadRecord(0x0040, CatalogSchema);
        string name = reference.ReadName(characterLimit, ref remainingCharacters);
        int pool = reference.ReadNarrow();
        int index = reference.ReadUInt16();
        int inlineOrdinal = reference.ReadUInt16();
        if (pool != 0 || inlineOrdinal != index || index >= definitions.Count) {
            throw new NotSupportedException("The Crystal saved-data catalog contains a non-inline database field.");
        }
        var definition = definitions[index];
        if (definition.Name.Length == 0 || !name.EndsWith("." + definition.Name, StringComparison.Ordinal)) {
            throw new InvalidDataException("A Crystal saved field does not match its declared database field.");
        }
        header.Skip(2);
        return new Field(name, header.ReadUInt16(), definition.Type);
    }

    private static CrystalSavedIndexCatalog ReadBatches(CrystalRecordReader structure, List<Field> fields,
        OfficeLegacyImportLimits limits, CancellationToken cancellationToken) {
        int width = structure.ReadUInt16();
        structure.Skip(4);
        int count = structure.ReadInt32();
        if ((long)count * fields.Count > limits.MaxItems) {
            throw new OfficeInspectionResourceLimitException("crystal-saved-data", nameof(limits.MaxItems), limits.MaxItems);
        }
        if (fields[0].Offset == 0 || fields[fields.Count - 1].Offset >= width) {
            throw new InvalidDataException("The Crystal saved field layout exceeds its persistent record width.");
        }
        structure.Skip(12);
        int streamId = structure.ReadInt32();
        // Skip the other stream references and read the byte length of the first stream span.
        structure.Skip(26);
        int batchBytes = structure.ReadInt32();
        structure.Skip(32);
        int batchCount = structure.ReadUInt16();
        if (structure.ReadUInt16() != 0 || structure.ReadUInt16() != 0 || structure.ReadUInt16() != 0) {
            throw new NotSupportedException("Crystal memo and supplemental saved-data batches are unsupported.");
        }
        if (count < 1 || batchCount != (count + 999L) / 1000) {
            throw new InvalidDataException("The declared count of Crystal index batches disagrees with the saved row count.");
        }

        var batches = new Batch[batchCount];
        int bytePosition = 0;
        int rowPosition = 0;
        int columnCount = fields.Count(field => field.Type == CrystalSavedFieldType.String) * 3;
        for (int i = 0; i < batches.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            var record = structure.ReadRecord(0x006d, 0x0800);
            int rows = record.ReadInt32();
            int packedWidth = record.ReadInt32();
            int offset = record.ReadInt32();
            int length = record.ReadInt32();
            if (rows != Math.Min(1000, count - rowPosition) || offset != bytePosition || length < 1
                || length > batchBytes - bytePosition || packedWidth < 1 || packedWidth > width
                || record.ReadUInt16() != columnCount) {
                throw new InvalidDataException("The Crystal saved index has invalid batch bounds or column metadata.");
            }
            var columns = new int[columnCount];
            for (int column = 0; column < columns.Length; column++) columns[column] = record.ReadInt32();
            batches[i] = new Batch(rows, packedWidth, offset, length, columns);
            bytePosition += length;
            rowPosition += rows;
        }
        if (bytePosition != batchBytes || rowPosition != count) {
            throw new InvalidDataException("The Crystal saved index batches do not cover the declared stream span.");
        }
        return new CrystalSavedIndexCatalog(fields, streamId, width, count, batches);
    }

    internal sealed class Field {
        internal Field(string name, int offset, CrystalSavedFieldType type) => (Name, Offset, Type) = (name, offset, type);
        internal string Name { get; }
        internal int Offset { get; }
        internal CrystalSavedFieldType Type { get; }
        internal Type ClrType => Type switch {
            CrystalSavedFieldType.Int32 => typeof(int),
            CrystalSavedFieldType.Number => typeof(double),
            CrystalSavedFieldType.Currency => typeof(decimal),
            CrystalSavedFieldType.String => typeof(string),
            CrystalSavedFieldType.DateTime => typeof(DateTime),
            _ => throw new NotSupportedException($"Crystal saved field type {(int)Type} is unsupported.")
        };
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
    Int32 = 4,
    Number = 6,
    Currency = 7,
    String = 11,
    DateTime = 15
}
