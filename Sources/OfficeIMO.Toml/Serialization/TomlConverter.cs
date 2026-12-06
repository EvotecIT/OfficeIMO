namespace OfficeIMO.Toml;

/// <summary>
/// Reads and writes the values of one type in place of the serializer's own handling. Derive from
/// <see cref="TomlConverter{T}"/> and add the converter to <see cref="TomlSerializerOptions.Converters"/>.
/// </summary>
public abstract class TomlConverter {
    private protected TomlConverter() {
    }

    /// <summary>Gets the type whose values the converter reads and writes.</summary>
    public abstract Type Type { get; }

    internal abstract TomlTypeInfo CreateTypeInfo(TomlSerializerOptions options);
}

/// <summary>
/// Reads and writes values of <typeparamref name="T"/>. Reading hands the converter each value's node; writing asks it
/// for a value to write in its place, which the serializer writes on the key's line: a string, number, boolean, date or
/// time, a list as an array, a dictionary or object as an inline table. A converted value cannot be the document root,
/// which is always a table.
/// </summary>
/// <typeparam name="T">The type the converter handles.</typeparam>
public abstract class TomlConverter<T> : TomlConverter {
    /// <summary>Creates the converter.</summary>
    // Only this class opens the non-generic base to derivation, which is the intended extension point.
#pragma warning disable RS0022
    protected TomlConverter() {
    }
#pragma warning restore RS0022

    /// <inheritdoc />
    public sealed override Type Type => typeof(T);

    /// <summary>Reads a value from its node.</summary>
    /// <param name="node">The value's node in the document being read.</param>
    /// <param name="options">The options the serializer runs with.</param>
    public abstract T Read(TomlNode node, TomlSerializerOptions options);

    /// <summary>Returns the value to write in place of a non-null <paramref name="value"/>.</summary>
    /// <param name="value">The value.</param>
    /// <param name="options">The options the serializer runs with.</param>
    public abstract object Write(T value, TomlSerializerOptions options);

    internal sealed override TomlTypeInfo CreateTypeInfo(TomlSerializerOptions options) => new TomlTypeInfo<T>(options, new TomlCustomCodec<T>(this, options));
}

/// <summary>Runs a <see cref="TomlConverter{T}"/> inside the serializer.</summary>
internal sealed class TomlCustomCodec<T> : TomlCodec<T> {
    private readonly TomlConverter<T> _converter;
    private readonly TomlSerializerOptions _options;
    public TomlCustomCodec(TomlConverter<T> converter, TomlSerializerOptions options) {
        _converter = converter;
        _options = options;
    }

    public override bool TracksReferences => false;

    // A node of the serializer's data tree has no document node; asking for one makes the serializer read the text
    // again as a document.
    public override T Read(TomlReadNode node, TomlReadState state) => _converter.Read(node.Node, _options);

    public override void Write(TomlEmitter emitter, T value, TomlWriteState state) {
        object? written = _converter.Write(value, _options);
        if (written is null) throw new InvalidOperationException("The converter for " + TomlSerializationErrors.TypeName(typeof(T)) + " returned null, which TOML cannot write.");
        // A returned list or dictionary is written by enumerating it, which needs no metadata for its own type (an array
        // a generated context never registered, or a non-generic collection); its items and entries still use the
        // options' converters. Any other replacement is written as the serializer itself writes its type, so a converter
        // never runs on its own output.
        if (written is IEnumerable and not string and not byte[]) {
            _options.GetTypeInfo(typeof(object)).WriteBoxed(emitter, written, state);
            return;
        }
        _options.GetOwnTypeInfo(written.GetType()).WriteBoxed(emitter, written, state);
    }
}
