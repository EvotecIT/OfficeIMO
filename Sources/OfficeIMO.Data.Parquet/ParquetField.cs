using System.Globalization;
using System.Numerics;

namespace OfficeIMO.Data.Parquet;

/// <summary>Parquet value types exposed through the tabular reader.</summary>
public enum ParquetType {
    /// <summary>A Boolean value.</summary>
    Boolean,
    /// <summary>An eight-bit signed integer.</summary>
    Int8,
    /// <summary>A sixteen-bit signed integer.</summary>
    Int16,
    /// <summary>A thirty-two-bit signed integer.</summary>
    Int32,
    /// <summary>A sixty-four-bit signed integer.</summary>
    Int64,
    /// <summary>An eight-bit unsigned integer.</summary>
    UInt8,
    /// <summary>A sixteen-bit unsigned integer.</summary>
    UInt16,
    /// <summary>A thirty-two-bit unsigned integer.</summary>
    UInt32,
    /// <summary>A sixty-four-bit unsigned integer.</summary>
    UInt64,
    /// <summary>A single-precision floating point value.</summary>
    Single,
    /// <summary>A double-precision floating point value.</summary>
    Double,
    /// <summary>A UTF-8 string.</summary>
    String,
    /// <summary>A variable-length byte array.</summary>
    Binary,
    /// <summary>A fixed-length byte array.</summary>
    FixedBinary,
    /// <summary>A scaled decimal value.</summary>
    Decimal,
    /// <summary>A calendar date.</summary>
    Date,
    /// <summary>A time of day at millisecond precision.</summary>
    TimeMillis,
    /// <summary>A time of day at microsecond precision.</summary>
    TimeMicros,
    /// <summary>A time of day represented by nanoseconds since midnight.</summary>
    TimeNanos,
    /// <summary>A timestamp at millisecond precision.</summary>
    TimestampMillis,
    /// <summary>A timestamp at microsecond precision.</summary>
    TimestampMicros,
    /// <summary>A timestamp represented by nanoseconds from the Parquet epoch.</summary>
    TimestampNanos,
    /// <summary>A universally unique identifier.</summary>
    Uuid,
    /// <summary>A group of named fields.</summary>
    Struct,
    /// <summary>A sequence of values.</summary>
    List,
    /// <summary>A sequence of key/value pairs.</summary>
    Map
}

/// <summary>Represents a decimal that can exceed the precision or scale of System.Decimal.</summary>
public sealed class ParquetDecimal : IFormattable {
    /// <summary>Creates a decimal from its exact unscaled integer and nonnegative scale.</summary>
    public ParquetDecimal(BigInteger unscaledValue, int scale) {
        if (scale < 0) throw new ArgumentOutOfRangeException(nameof(scale));
        UnscaledValue = unscaledValue;
        Scale = scale;
    }

    /// <summary>Gets the integer coefficient.</summary>
    public BigInteger UnscaledValue { get; }
    /// <summary>Gets the number of decimal places.</summary>
    public int Scale { get; }

    /// <summary>Returns the exact value in invariant notation, such as <c>-12.3400</c>.</summary>
    public override string ToString() => ToString(null, CultureInfo.InvariantCulture);

    /// <summary>Returns the exact value using the provider's negative sign and decimal separator; the format is ignored.</summary>
    public string ToString(string? format, IFormatProvider? formatProvider) {
        var numbers = NumberFormatInfo.GetInstance(formatProvider);
        string text = BigInteger.Abs(UnscaledValue).ToString(CultureInfo.InvariantCulture);
        if (Scale > 0) {
            if (text.Length <= Scale) text = new string('0', Scale - text.Length + 1) + text;
            text = text.Substring(0, text.Length - Scale) + numbers.NumberDecimalSeparator + text.Substring(text.Length - Scale);
        }
        return UnscaledValue.Sign < 0 ? numbers.NegativeSign + text : text;
    }
}

/// <summary>Defines an immutable Parquet schema field.</summary>
public sealed class ParquetField {
    internal ParquetField(string name, ParquetType type, int repetition, int physical, int length, int precision,
        int scale, bool utc, ParquetField[] children) {
        Name = name;
        Type = type;
        Repetition = repetition;
        Physical = physical;
        Length = length;
        Precision = precision;
        Scale = scale;
        IsAdjustedToUtc = utc;
        Children = Array.AsReadOnly(children);
    }

    /// <summary>Gets the field name.</summary>
    public string Name { get; }
    /// <summary>Gets the Parquet type.</summary>
    public ParquetType Type { get; }
    /// <summary>Indicates that the field can hold null.</summary>
    public bool IsNullable => Repetition == 1;
    /// <summary>Indicates that the field is a physical repeated field.</summary>
    public bool IsRepeated => Repetition == 2;
    /// <summary>Gets the width in bytes of a fixed-length binary value.</summary>
    public int Length { get; }
    /// <summary>Gets the decimal precision.</summary>
    public int Precision { get; }
    /// <summary>Gets the decimal scale.</summary>
    public int Scale { get; }
    /// <summary>Indicates that the time or timestamp carries Parquet UTC semantics.</summary>
    public bool IsAdjustedToUtc { get; }
    /// <summary>Gets the immediate schema children, including physical LIST and MAP wrappers.</summary>
    public IReadOnlyList<ParquetField> Children { get; }

    /// <summary>
    /// The largest decimal precision read or written, far above the 38 digits of Spark and the 76 of Arrow's decimal256.
    /// It bounds the text a decimal formats to, so a file cannot declare a scale that pads a value to gigabytes.
    /// </summary>
    internal const int MaximumDecimalPrecision = 1000;

    internal int Physical { get; }
    internal int Repetition { get; }
    internal ParquetField As(string name, int repetition) =>
        new(name, Type, repetition, Physical, Length, Precision, Scale, IsAdjustedToUtc, Children.ToArray());

    /// <summary>
    /// The field as the writer stores it: a deprecated INT96 timestamp, read as a UTC timestamp, becomes an INT64 UTC
    /// microsecond timestamp, so a schema taken from a reader can be written back.
    /// </summary>
    internal ParquetField Writable(int depth = 0) {
        // The same 32-level limit the schema applies; checked here first because this walk runs before it.
        if (depth >= 32) throw Wire.Invalid("Schema nesting exceeds 32 levels.");
        if (Physical == 3) return new(Name, ParquetType.TimestampMicros, Repetition, 2, 0, 0, 0, true, Array.Empty<ParquetField>());
        if (Children.Count == 0) return this;
        var children = Children.Select(child => child.Writable(depth + 1)).ToArray();
        return children.SequenceEqual(Children)
            ? this : new(Name, Type, Repetition, Physical, Length, Precision, Scale, IsAdjustedToUtc, children);
    }

    /// <summary>Creates a primitive field. Decimal requires precision and scale. FixedBinary requires a length.
    /// Use a length of 12 for a timestamp with a signed 96-bit carrier.</summary>
    public static ParquetField Primitive(string name, ParquetType type, bool nullable = true, int length = 0,
        int precision = 0, int scale = 0, bool adjustedToUtc = false) {
        ValidateName(name);
        int physical = type switch {
            ParquetType.Boolean => 0,
            ParquetType.Int64 or ParquetType.UInt64 or ParquetType.TimeMicros or ParquetType.TimeNanos
                or ParquetType.TimestampMillis or ParquetType.TimestampMicros or ParquetType.TimestampNanos => 2,
            ParquetType.Int8 or ParquetType.Int16 or ParquetType.Int32 or ParquetType.UInt8 or ParquetType.UInt16
                or ParquetType.UInt32 or ParquetType.TimeMillis or ParquetType.Date => 1,
            ParquetType.Single => 4,
            ParquetType.Double => 5,
            ParquetType.Binary or ParquetType.String or ParquetType.Decimal => 6,
            ParquetType.Uuid or ParquetType.FixedBinary => 7,
            _ => throw new ArgumentException("Expected a primitive Parquet type.", nameof(type))
        };
        if (type == ParquetType.Uuid) length = 16;
        if (type is >= ParquetType.TimestampMillis and <= ParquetType.TimestampNanos && length != 0) {
            if (length != 12) throw new ArgumentOutOfRangeException(nameof(length), "A wide timestamp has a width of 12 bytes.");
            physical = 7;
        }
        if (physical == 7 && length <= 0) throw new ArgumentOutOfRangeException(nameof(length));
        if (type == ParquetType.Decimal && (precision <= 0 || precision > MaximumDecimalPrecision || scale < 0 || scale > precision))
            throw new ArgumentException("Decimal requires a precision from 1 to " + MaximumDecimalPrecision.ToString(CultureInfo.InvariantCulture) + " and a scale between zero and precision.");
        return new ParquetField(name, type, nullable ? 1 : 0, physical, length, precision, scale, adjustedToUtc, Array.Empty<ParquetField>());
    }

    /// <summary>Creates a struct whose values are read-only dictionaries keyed by child name.</summary>
    public static ParquetField Struct(string name, IEnumerable<ParquetField> fields, bool nullable = true) =>
        Group(name, ParquetType.Struct, nullable ? 1 : 0, fields.ToArray());

    /// <summary>Creates a standard three-level LIST field.</summary>
    public static ParquetField List(string name, ParquetField element, bool nullable = true) {
        ArgumentNullException.ThrowIfNull(element);
        if (element.IsRepeated) throw new ArgumentException("A LIST element must be optional or required.", nameof(element));
        return Group(name, ParquetType.List, nullable ? 1 : 0,
            new[] { Group("list", ParquetType.Struct, 2, new[] { element.As("element", element.Repetition) }) });
    }

    /// <summary>Creates a standard three-level MAP field with a required key.</summary>
    public static ParquetField Map(string name, ParquetField key, ParquetField value, bool nullable = true) {
        ArgumentNullException.ThrowIfNull(key);
        ArgumentNullException.ThrowIfNull(value);
        if (key.IsRepeated || value.IsRepeated) throw new ArgumentException("A MAP key or value must be optional or required.");
        return Group(name, ParquetType.Map, nullable ? 1 : 0,
            new[] { Group("key_value", ParquetType.Struct, 2, new[] { key.As("key", 0), value.As("value", value.Repetition) }) });
    }

    internal static ParquetField Group(string name, ParquetType type, int repetition, ParquetField[] fields) {
        ValidateName(name);
        if (fields.Length == 0 || fields.Select(field => field.Name).Distinct(StringComparer.Ordinal).Count() != fields.Length)
            throw new ArgumentException("A Parquet group requires distinct, nonempty fields.", nameof(fields));
        return new ParquetField(name, type, repetition, -1, 0, 0, 0, false, fields);
    }

    private static void ValidateName(string name) {
        if (string.IsNullOrEmpty(name)) throw new ArgumentException("A Parquet field name is required.", nameof(name));
    }
}
