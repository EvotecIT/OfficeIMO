namespace OfficeIMO.Data.Parquet;

internal sealed class Footer {
    internal readonly ParquetField[] Fields;
    internal readonly SchemaNode[] Roots;
    internal readonly SchemaNode[] Leaves;
    internal readonly RowGroup[] Groups;
    internal readonly long Rows;
    internal readonly long Offset;
    internal readonly string? CreatedBy;
    internal readonly IReadOnlyDictionary<string, string?> Properties;
    internal readonly int Version;
    internal static readonly byte[] Magic = { 80, 65, 82, 49 };

    private Footer(Compact metadata, long offset, ParquetReaderOptions options) {
        Offset = offset;
        Version = metadata.Int(1);
        if (Version != 1 && Version != 2) throw new NotSupportedException($"Parquet metadata version {Version} is unsupported.");
        if (metadata.Has(8)) throw new NotSupportedException("Encrypted Parquet is unsupported.");
        Fields = Schema.Read(metadata.List<Compact>(2));
        (Roots, Leaves) = BuildSchema(Fields);
        Rows = metadata.Integer(3);
        var rows = metadata.List<Compact>(4);
        if (rows.Length > options.MaxRowGroups) throw Wire.Invalid("The row-group count exceeds the configured limit.");
        Groups = rows.Select(row => new RowGroup(row, Leaves, offset)).ToArray();
        if (Rows < 0 || Rows != Groups.Sum(group => group.Rows)) throw Wire.Invalid("The file and row-group row counts differ.");
        CreatedBy = metadata.Has(6) ? metadata.String(6) : null;
        var properties = new Dictionary<string, string?>(StringComparer.Ordinal);
        if (metadata.Has(5))
            foreach (Compact pair in metadata.List<Compact>(5)) properties[pair.String(1)] = pair.Has(2) ? pair.String(2) : null;
        Properties = new System.Collections.ObjectModel.ReadOnlyDictionary<string, string?>(properties);
    }

    internal static (SchemaNode[] Roots, SchemaNode[] Leaves) BuildSchema(ParquetField[] fields) {
        if (fields.Length == 0 || fields.Select(field => field.Name).Distinct(StringComparer.Ordinal).Count() != fields.Length)
            throw new ArgumentException("A Parquet schema requires distinct, nonempty fields.", nameof(fields));
        var leaves = new List<SchemaNode>();
        var roots = fields.Select(field => new SchemaNode(field, 0, 0, Array.Empty<string>(), leaves)).ToArray();
        return (roots, leaves.ToArray());
    }

    internal static Footer Read(Stream input, ParquetReaderOptions options, CancellationToken token) {
        if (!input.CanRead || !input.CanSeek) throw new ArgumentException("Parquet reading requires a readable, seekable stream.", nameof(input));
        if (input.Length < 12) throw Wire.Invalid("File is too short.");
        input.Position = 0;
        ValidateMagic(input, token);
        input.Position = input.Length - 8;
        int length = Wire.Count(Wire.ReadUInt(input, 4), options.MaxFooterBytes);
        ValidateMagic(input, token);
        long offset = input.Length - 8 - length;
        if (offset < 4 || length == 0) throw Wire.Invalid("The footer offset is outside the file.");
        input.Position = offset;
        using var section = new HeaderWindow(input, length, token);
        // Every item takes at least one byte, so a count above the footer length is damage rather than the configured limit.
        var metadata = Compact.Read(section, length, Math.Min(length, options.MaxMetadataItems),
            options.MaxMetadataItems <= length ? nameof(ParquetReaderOptions.MaxMetadataItems) : null);
        if (section.Position != section.Length) throw Wire.Invalid("Trailing bytes in the file metadata.");
        return new Footer(metadata, offset, options);
    }

    private static void ValidateMagic(Stream input, CancellationToken token) {
        if (!Wire.Bytes(input, 4, token).SequenceEqual(Magic)) throw Wire.Invalid("Missing PAR1 file signature.");
    }
}

internal sealed class RowGroup {
    internal readonly long Rows;
    internal readonly ColumnChunk[] Columns;

    internal RowGroup(Compact group, SchemaNode[] leaves, long footerOffset) {
        Rows = group.Integer(3);
        if (Rows < 0) throw Wire.Invalid("Negative row-group row count.");
        var columns = group.List<Compact>(1);
        if (columns.Length != leaves.Length) throw Wire.Invalid("Unexpected column count in row group.");
        Columns = new ColumnChunk[columns.Length];
        for (int i = 0; i < Columns.Length; i++)
            Columns[i] = new ColumnChunk(columns[i], leaves[i], footerOffset);
    }
}

internal sealed class ColumnChunk {
    internal readonly long Offset;
    internal readonly long End;
    internal readonly long Count;
    internal readonly int Codec;

    internal ColumnChunk(Compact column, SchemaNode leaf, long footerOffset) {
        if (column.Has(1) && column.String(1).Length > 0) throw new NotSupportedException("External Parquet column chunks are unsupported.");
        if (column.Has(8) || column.Has(9)) throw new NotSupportedException("Encrypted Parquet column chunks are unsupported.");
        var metadata = column.Structure(3);
        if (!metadata.List<byte[]>(3).Select(Wire.Utf8.GetString).SequenceEqual(leaf.Path)
            || metadata.Int(1) != leaf.Field.Physical) throw Wire.Invalid("Column chunk does not match the schema.");
        Count = metadata.Integer(5);
        Codec = metadata.Int(4);
        long dataOffset = metadata.Integer(9);
        Offset = metadata.Integer(11, dataOffset);
        long size = metadata.Integer(7);
        if (Count < 0 || size < 0 || Offset < 4 || Offset > footerOffset || size > footerOffset - Offset
            || (Count > 0 && (dataOffset < Offset || dataOffset >= Offset + size)))
            throw Wire.Invalid("A column chunk exceeds the file's data region.");
        End = Offset + size;
    }
}
