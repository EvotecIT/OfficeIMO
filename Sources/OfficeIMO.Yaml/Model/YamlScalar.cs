namespace OfficeIMO.Yaml;

/// <summary>
/// A scalar node: plain, quoted or block text. A loaded scalar keeps its source spelling (<c>TRUE</c>, <c>0x1F</c>,
/// <c>~</c>) and decodes its value once, on first use. An omitted node (<c>key:</c> with no value) is an empty plain scalar.
/// </summary>
/// <remarks>
/// Setting a value equal to the current one under the document's schema keeps the source text, so setting
/// <see langword="true"/> on <c>TRUE</c> changes nothing. A different value keeps the scalar's style when that style can
/// represent it, and otherwise takes the most conservative style that does.
/// </remarks>
public sealed class YamlScalar : YamlNode {
    internal readonly int _valueStart;
    /// <summary>The token flags, with the chomping indicator above them. Most nodes of a document are scalars, so theirs are packed.</summary>
    private readonly byte _encoding;
    private const int ChompingShift = 5;
    /// <summary>
    /// The value as a string once it was read or set, or, for the few scalars with an anchor, tag, comment edit or block
    /// indentation, the properties that also hold it. Most nodes of a document are scalars, so they share one field.
    /// </summary>
    private object? _content;

    internal string? _value {
        get => _content is YamlNodeProperties properties ? properties.ScalarValue : (string?)_content;
        set {
            if (_content is YamlNodeProperties properties) properties.ScalarValue = value;
            else _content = value;
        }
    }

    internal override YamlNodeProperties? _properties {
        get => _content as YamlNodeProperties;
        set {
            if (value is not null && !ReferenceEquals(value, _content)) {
                value.ScalarValue = _value;
                value.ScalarIndent = _indent;
            }
            _content = value is null ? _value : value;
        }
    }

    /// <summary>The indentation of a loaded block scalar's content, or 0.</summary>
    internal int _indent {
        get => _content is YamlNodeProperties properties ? properties.ScalarIndent : 0;
        set {
            if (_content is YamlNodeProperties properties) properties.ScalarIndent = value;
            else if (value != 0) (_properties = new YamlNodeProperties()).ScalarIndent = value;
        }
    }

    internal YamlScalar(YamlDocumentPart part, YamlNode? parent, YamlStyle style, int start, int end, int valueStart, int indent, YamlChomping chomping, YamlTokenFlags flags)
        : base(part, parent, style, start, end) {
        _valueStart = valueStart;
        _encoding = (byte)((int)flags | (int)chomping << ChompingShift);
        if (style is YamlStyle.Literal or YamlStyle.Folded) _indent = indent;
    }

    internal YamlTokenFlags _flags => (YamlTokenFlags)(_encoding & ((1 << ChompingShift) - 1));

    private YamlChomping _chomping => (YamlChomping)(_encoding >> ChompingShift);

    /// <summary>
    /// Where the value's text ends in the source: a scalar's span ends with its value, or with the closing quote behind it.
    /// Only a scalar that still reads from the source asks for it.
    /// </summary>
    internal int _valueEnd => _end - (_style is YamlStyle.SingleQuoted or YamlStyle.DoubleQuoted ? 1 : 0);

    /// <summary>
    /// Creates a string scalar, or a null scalar (<c>null</c>) when <paramref name="value"/> is <see langword="null"/>.
    /// The style is chosen when the scalar joins a document: plain when no YAML 1.2 core or YAML 1.1 reader could read the
    /// text as anything but a string, otherwise following the quoting its siblings use.
    /// </summary>
    public YamlScalar(string? value) : base(value is null ? YamlStyle.Plain : YamlStyle.None) {
        _value = value ?? "null";
    }

    /// <summary>
    /// Creates a string scalar with a requested style. When it joins a document, a style that cannot represent the value
    /// at its position gives way to the most conservative one that can. A plain style is kept even when the text reads as
    /// another type, so <c>new YamlScalar("on", YamlStyle.Plain)</c> writes <c>on</c>.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="style"/> is not a scalar style.</exception>
    public YamlScalar(string value, YamlStyle style) : base(YamlEdit.CheckScalarStyle(style)) {
        _value = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an integer scalar.</summary>
    public YamlScalar(long value) : base(YamlStyle.Plain) {
        _value = value.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>Creates a floating-point scalar spelled so YAML 1.2 and YAML 1.1 readers read the same float (<c>1.0</c>, <c>.inf</c>).</summary>
    public YamlScalar(double value) : base(YamlStyle.Plain) {
        _value = YamlScalarFormat.Format(value);
    }

    /// <summary>Creates a boolean scalar (<c>true</c> or <c>false</c>).</summary>
    public YamlScalar(bool value) : base(YamlStyle.Plain) {
        _value = YamlScalarFormat.Format(value);
    }

    /// <summary>
    /// Gets the scalar's raw text: for a loaded scalar the content between the quotes with escapes intact, or a block
    /// scalar's content lines with their indentation, without the header; for a scalar set by editing, the text saving
    /// writes for it, with the same parts removed. Use <see cref="YamlNode.AsString"/> for the decoded value.
    /// </summary>
    public string RawText => HasSourceSpan ? Document!._source.Substring(_valueStart, _valueEnd - _valueStart) : YamlModelWriter.RenderRawText(this);

    /// <summary>
    /// Sets a string value, or null with <see langword="null"/>. The style is kept when it can represent the value at
    /// this position; otherwise, or for <see cref="YamlStyle.None"/>, it is chosen as for a new scalar. An equal value
    /// keeps the source text.
    /// </summary>
    /// <returns>This scalar.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal YamlScalar SetValue(string? value, YamlStyle style = YamlStyle.None) {
        if (value is null) YamlEdit.AssignScalar(this, "null", YamlScalarKind.Null, YamlStyle.Plain);
        else YamlEdit.AssignScalar(this, value, YamlScalarKind.String, YamlEdit.CheckScalarStyle(style));
        return this;
    }

    /// <summary>Sets an integer value, keeping the source text when it already equals it (<c>0x1F</c> for 31).</summary>
    /// <returns>This scalar.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal YamlScalar SetValue(long value) {
        YamlEdit.AssignScalar(this, value.ToString(CultureInfo.InvariantCulture), YamlScalarKind.Integer, YamlStyle.Plain);
        return this;
    }

    /// <summary>Sets a floating-point value, keeping the source text when it already equals it.</summary>
    /// <returns>This scalar.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal YamlScalar SetValue(double value) {
        YamlEdit.AssignScalar(this, YamlScalarFormat.Format(value), YamlScalarKind.Float, YamlStyle.Plain);
        return this;
    }

    /// <summary>Sets a boolean value, keeping the source text when it already equals it (<c>TRUE</c>, or <c>yes</c> under YAML 1.1).</summary>
    /// <returns>This scalar.</returns>
    internal YamlScalar SetValue(bool value) {
        YamlEdit.AssignScalar(this, YamlScalarFormat.Format(value), YamlScalarKind.Boolean, YamlStyle.Plain);
        return this;
    }

    /// <summary>
    /// Gets what the scalar resolves to under its document's schema: null, boolean, integer, float, string, timestamp, a
    /// merge key or YAML 1.1 value key, or <see cref="YamlScalarKind.Custom"/> for a tag no schema resolves. Use it to pick
    /// the <see cref="YamlNode.GetValue{T}"/> type without trying each one.
    /// </summary>
    public YamlScalarKind Kind => TryGetKind(out YamlScalarKind kind) ? kind : YamlScalarKind.Custom;

    /// <summary>Gets the decoded value, decoding it on first use.</summary>
    internal string Value => _value ??= Decode();

    /// <summary>
    /// Gets the decoded value as a span without allocating when the raw text already is the value (single-line plain and
    /// quoted scalars without escapes).
    /// </summary>
    internal ReadOnlySpan<char> ValueSpan =>
        _value is not null ? _value.AsSpan()
        : YamlScalarDecoder.IsVerbatim(_style, _flags) ? Document!._source.AsSpan(_valueStart, _valueEnd - _valueStart)
        : Value.AsSpan();

    /// <summary>Resolves the scalar's kind as the reader does; returns false for tags no schema resolves.</summary>
    internal bool TryGetKind(out YamlScalarKind kind) {
        string? tag = Tag;
        bool plain = tag is null && _style == YamlStyle.Plain;
        bool resolved = YamlSchemaResolver.TryGetKind(tag, _style == YamlStyle.None ? YamlStyle.DoubleQuoted : _style, plain ? ValueSpan : default, Schema, out kind);
        // Outside strict mode the core schema reads '<<' as a merge key too, as YAML 1.1 does.
        if (plain && kind == YamlScalarKind.String && Schema == YamlSchema.Core && (_part?.MergeKeys ?? false) && IsMergeKey()) kind = YamlScalarKind.Merge;
        return resolved;
    }

    /// <summary>The schema used to parse numbers and booleans once the kind is known; failsafe text still parses with tags.</summary>
    internal YamlSchema NumericSchema => Schema == YamlSchema.Failsafe ? YamlSchema.Core : Schema;

    internal bool ResolvesToNull() {
        if (!TryGetKind(out YamlScalarKind kind) || kind != YamlScalarKind.Null) return false;
        return Tag is null || YamlSchemaResolver.IsNull(ValueSpan, NumericSchema);
    }

    /// <summary>Returns whether the scalar is the merge key <c>&lt;&lt;</c> in its document (see <see cref="YamlDocumentPart.MergeKeys"/>).</summary>
    internal bool IsMergeKey() {
        string? tag = Tag;
        if (tag is not null) return tag == YamlSchemaResolver.TagPrefix + "merge";
        if (_style != YamlStyle.Plain || !(_part?.MergeKeys ?? false)) return false;
        if (!HasSourceSpan) return _value == "<<";
        string source = Document!._source;
        return _valueEnd - _valueStart == 2 && source[_valueStart] == '<' && source[_valueStart + 1] == '<';
    }

    /// <summary>Values up to this length, such as <c>true</c>, <c>null</c> and small numbers, repeat often enough to share their strings.</summary>
    private const int SharedValueLength = 5;

    private string Decode() => (_state & YamlNodeState.VerbatimKey) != 0
        || (_valueEnd - _valueStart <= SharedValueLength && YamlScalarDecoder.IsVerbatim(_style, _flags))
        ? Document!._table!.KeyText(_valueStart, _valueEnd - _valueStart)
        : DecodeValue(Document!._source, _valueStart, _valueEnd, _style, _flags, _chomping, _indent);

    /// <summary>Decodes a loaded scalar's raw text into its value.</summary>
    internal static string DecodeValue(string source, int valueStart, int valueEnd, YamlStyle style, YamlTokenFlags flags, YamlChomping chomping, int indent) {
        ReadOnlySpan<char> raw = source.AsSpan(valueStart, valueEnd - valueStart);
        if (YamlScalarDecoder.IsVerbatim(style, flags)) return raw.Length == 0 ? string.Empty : raw.ToString();
        char[] buffer = ArrayPool<char>.Shared.Rent(raw.Length + 1);
        try {
            int length = YamlScalarDecoder.Decode(raw, style, chomping, indent, buffer);
            return new string(buffer, 0, length);
        } finally {
            ArrayPool<char>.Shared.Return(buffer);
        }
    }
}
