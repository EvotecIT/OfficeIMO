namespace OfficeIMO.Yaml;

/// <summary>
/// Reads and writes the values of one type in place of the serializer's own handling. Derive from
/// <see cref="YamlConverter{T}"/> and add the converter to <see cref="YamlSerializerOptions.Converters"/>.
/// </summary>
public abstract class YamlConverter {
    private protected YamlConverter() {
    }

    /// <summary>Gets the type whose values the converter reads and writes.</summary>
    public abstract Type Type { get; }

    internal abstract YamlTypeInfo CreateTypeInfo(YamlSerializerOptions options);
}

/// <summary>
/// Reads and writes values of <typeparamref name="T"/>. Reading hands the converter each non-null value as a detached
/// node, with aliases expanded; writing hands it a writer positioned where the value goes, for exactly one node. A null
/// scalar reads as the default of <typeparamref name="T"/>, and a null value writes as a null scalar, without asking the
/// converter.
/// </summary>
/// <typeparam name="T">The type the converter handles.</typeparam>
public abstract class YamlConverter<T> : YamlConverter {
    /// <summary>Creates the converter.</summary>
    // Only this class opens the non-generic base to derivation, which is the intended extension point.
#pragma warning disable RS0022
    protected YamlConverter() {
    }
#pragma warning restore RS0022

    /// <inheritdoc />
    public sealed override Type Type => typeof(T);

    /// <summary>Reads a value from its node.</summary>
    /// <param name="node">The value's node: a scalar, mapping or sequence that belongs to no document.</param>
    /// <param name="options">The options the serializer runs with.</param>
    public abstract T Read(YamlNode node, YamlSerializerOptions options);

    /// <summary>Writes a non-null value as one node: a scalar, or a mapping or sequence with everything inside it.</summary>
    /// <param name="writer">The writer, positioned where the value goes.</param>
    /// <param name="value">The value.</param>
    /// <param name="options">The options the serializer runs with.</param>
    public abstract void Write(YamlWriter writer, T value, YamlSerializerOptions options);

    internal sealed override YamlTypeInfo CreateTypeInfo(YamlSerializerOptions options) => new YamlTypeInfo<T>(options, new YamlCustomCodec<T>(this, options));
}

/// <summary>Runs a <see cref="YamlConverter{T}"/> inside the serializer.</summary>
internal sealed class YamlCustomCodec<T> : YamlCodec<T> {
    private readonly YamlConverter<T> _converter;
    private readonly YamlSerializerOptions _options;

    public YamlCustomCodec(YamlConverter<T> converter, YamlSerializerOptions options) {
        _converter = converter;
        _options = options;
    }

    public override T Read(YamlEventCursor cursor, YamlReadState state) => _converter.Read(ReadNode(cursor), _options);

    public override void Write(YamlWriter writer, T value, YamlWriteState state) => _converter.Write(writer, value, _options);

    /// <summary>Builds a detached node from the events of the node at the cursor, expanding aliases.</summary>
    private static YamlNode ReadNode(YamlEventCursor cursor) {
        // Scalars keep the input's schema, so a YAML 1.1 'yes' still reads as a boolean.
        YamlSchema schema = cursor.Schema;
        var builder = new YamlNodeBuilder { Schema = schema == YamlSchema.Core ? null : schema };
        int depth = 0;
        while (true) {
            if (cursor.TokenType == YamlTokenType.Alias) cursor.ExpandAlias();
            switch (cursor.TokenType) {
                case YamlTokenType.MappingStart:
                case YamlTokenType.SequenceStart:
                    if (cursor.Tag is { } collectionTag) builder.SetTag(collectionTag);
                    builder.StartCollection(cursor.TokenType == YamlTokenType.MappingStart, cursor.Style == YamlStyle.Flow ? YamlStyle.Flow : YamlStyle.Block);
                    depth++;
                    break;
                case YamlTokenType.MappingEnd:
                case YamlTokenType.SequenceEnd:
                    builder.EndCollection(cursor.TokenType == YamlTokenType.MappingEnd);
                    depth--;
                    break;
                case YamlTokenType.Scalar:
                    if (cursor.Tag is { } scalarTag) builder.SetTag(scalarTag);
                    builder.Scalar(new YamlScalar(cursor.GetString(), cursor.Style));
                    break;
                default:
                    throw new YamlException(YamlErrorCodes.UnexpectedToken, "The YAML input has no node here.", cursor.Position);
            }
            if (depth == 0) return builder.Root!;
            if (!cursor.Read()) throw YamlSerializationErrors.UnexpectedEnd(cursor);
        }
    }
}
