using System.Globalization;

namespace OfficeIMO;

/// <summary>The kinds of value a custom document property holds.</summary>
public enum OfficeCustomPropertyType {
    /// <summary>Text.</summary>
    Text,

    /// <summary>A whole number.</summary>
    NumberInteger,

    /// <summary>A floating-point number.</summary>
    NumberDouble,

    /// <summary>A yes/no (boolean) value.</summary>
    YesNo,

    /// <summary>A date and time.</summary>
    DateTime,

    /// <summary>Binary data.</summary>
    Binary
}

/// <summary>
/// An immutable custom document property value, as stored in the custom properties part of a Word, Excel or
/// PowerPoint file. Create one with a constructor for the kind of value, or with <see cref="FromValue"/>.
/// </summary>
public sealed class OfficeCustomProperty : IEquatable<OfficeCustomProperty> {
    private readonly object _value;

    /// <summary>Creates a text property.</summary>
    /// <param name="value">The text.</param>
    public OfficeCustomProperty(string value) : this(value ?? throw new ArgumentNullException(nameof(value)), OfficeCustomPropertyType.Text) { }

    /// <summary>Creates a yes/no property.</summary>
    /// <param name="value">The value.</param>
    public OfficeCustomProperty(bool value) : this(value, OfficeCustomPropertyType.YesNo) { }

    /// <summary>Creates a date property.</summary>
    /// <param name="value">The date and time.</param>
    public OfficeCustomProperty(DateTime value) : this(value, OfficeCustomPropertyType.DateTime) { }

    /// <summary>Creates a 32-bit whole-number property.</summary>
    /// <param name="value">The number.</param>
    public OfficeCustomProperty(int value) : this(value, OfficeCustomPropertyType.NumberInteger) { }

    /// <summary>Creates a 64-bit whole-number property.</summary>
    /// <param name="value">The number.</param>
    public OfficeCustomProperty(long value) : this(value, OfficeCustomPropertyType.NumberInteger) { }

    /// <summary>Creates a floating-point number property.</summary>
    /// <param name="value">The number.</param>
    public OfficeCustomProperty(double value) : this(value, OfficeCustomPropertyType.NumberDouble) { }

    /// <summary>Creates a binary property. The bytes are copied.</summary>
    /// <param name="value">The data.</param>
    public OfficeCustomProperty(byte[] value) : this(CopyBytes(value ?? throw new ArgumentNullException(nameof(value))), OfficeCustomPropertyType.Binary) { }

    /// <summary>Creates a property from a value a format read; the caller passes a value that matches <paramref name="type"/>.</summary>
    internal OfficeCustomProperty(object value, OfficeCustomPropertyType type) {
        _value = value ?? throw new ArgumentNullException(nameof(value));
        PropertyType = type;
    }

    /// <summary>Gets the kind of value the property holds.</summary>
    public OfficeCustomPropertyType PropertyType { get; }

    /// <summary>
    /// Gets the value: a <see cref="string"/>, <see cref="bool"/>, <see cref="System.DateTime"/>, whole number,
    /// <see cref="double"/> (or <see cref="decimal"/> as read from the file) or a copy of the binary data.
    /// </summary>
    public object Value => _value is byte[] bytes ? CopyBytes(bytes) : _value;

    /// <summary>Gets the text, or <see langword="null"/> when the property holds something else.</summary>
    public string? Text => PropertyType == OfficeCustomPropertyType.Text && VectorMarkup == null ? _value as string : null;

    /// <summary>Gets the yes/no value, or <see langword="null"/> when the property holds something else.</summary>
    public bool? Bool => _value is bool value ? value : null;

    /// <summary>Gets the date, or <see langword="null"/> when the property holds something else.</summary>
    public DateTime? Date => _value is DateTime value ? value : null;

    /// <summary>Gets the whole number, or <see langword="null"/> when the property holds something else or a value outside <see cref="long"/>.</summary>
    public long? NumberInteger => _value switch {
        int value => value,
        long value => value,
        short value => value,
        sbyte value => value,
        byte value => value,
        ushort value => value,
        uint value => value,
        ulong value when value <= long.MaxValue => (long)value,
        _ => null
    };

    /// <summary>Gets the floating-point number, or <see langword="null"/> when the property holds something else.</summary>
    public double? NumberDouble => _value switch {
        double value => value,
        decimal value => (double)value,
        float value => value,
        _ => null
    };

    /// <summary>Gets a copy of the binary data, or <see langword="null"/> when the property holds something else.</summary>
    public byte[]? Binary => _value is byte[] bytes ? CopyBytes(bytes) : null;

    /// <summary>The source <c>vt:vector</c> markup of a vector value a document carried, kept so it saves unchanged.</summary>
    internal string? VectorMarkup { get; private set; }

    /// <summary>The value without copying binary data.</summary>
    internal object RawValue => _value;

    /// <summary>Creates a property that keeps a vector value as its source markup.</summary>
    internal static OfficeCustomProperty FromVector(string markup) =>
        new OfficeCustomProperty(markup, OfficeCustomPropertyType.Text) { VectorMarkup = markup };

    /// <summary>
    /// Creates a property from a value whose type is known only at run time: text, <see cref="bool"/>,
    /// <see cref="System.DateTime"/>, <see cref="DateTimeOffset"/> (stored as UTC), any integer type, <see cref="float"/>,
    /// <see cref="double"/>, <see cref="decimal"/> or a byte array. Other values are stored as their invariant text.
    /// </summary>
    /// <param name="value">The value, or an existing <see cref="OfficeCustomProperty"/>, which is returned as is.</param>
    /// <returns>The property.</returns>
    public static OfficeCustomProperty FromValue(object value) {
        ArgumentNullException.ThrowIfNull(value);
        return value switch {
            OfficeCustomProperty property => property,
            string text => new OfficeCustomProperty(text),
            bool boolean => new OfficeCustomProperty(boolean),
            DateTime date => new OfficeCustomProperty(date),
            DateTimeOffset date => new OfficeCustomProperty(date.UtcDateTime),
            byte[] bytes => new OfficeCustomProperty(bytes),
            int or short or sbyte or byte or ushort => new OfficeCustomProperty(Convert.ToInt32(value, CultureInfo.InvariantCulture)),
            long number when number >= int.MinValue && number <= int.MaxValue => new OfficeCustomProperty((int)number),
            uint number when number <= int.MaxValue => new OfficeCustomProperty((int)number),
            ulong number when number <= int.MaxValue => new OfficeCustomProperty((int)number),
            long number => new OfficeCustomProperty(number),
            uint number => new OfficeCustomProperty((long)number),
            ulong number when number <= long.MaxValue => new OfficeCustomProperty((long)number),
            ulong => throw new ArgumentOutOfRangeException(nameof(value), "Whole numbers above Int64.MaxValue cannot be stored in a document property."),
            float number => new OfficeCustomProperty((double)number),
            double number => new OfficeCustomProperty(number),
            decimal number => new OfficeCustomProperty((double)number),
            _ => new OfficeCustomProperty(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty)
        };
    }

    /// <inheritdoc />
    public bool Equals(OfficeCustomProperty? other) {
        if (other is null) return false;
        if (ReferenceEquals(this, other)) return true;
        if (PropertyType != other.PropertyType) return false;
        if (_value is byte[] left && other._value is byte[] right) return left.AsSpan().SequenceEqual(right);
        return Equals(_value, other._value);
    }

    /// <inheritdoc />
    public override bool Equals(object? obj) => Equals(obj as OfficeCustomProperty);

    /// <inheritdoc />
    public override int GetHashCode() {
        int hash = (int)PropertyType * 397;
        return _value is byte[] bytes ? hash ^ bytes.Length : hash ^ _value.GetHashCode();
    }

    /// <summary>Returns the value as invariant text.</summary>
    /// <returns>The text form of the value.</returns>
    public override string ToString() => _value switch {
        byte[] bytes => Convert.ToBase64String(bytes),
        DateTime date => date.ToString("o", CultureInfo.InvariantCulture),
        _ => Convert.ToString(_value, CultureInfo.InvariantCulture) ?? string.Empty
    };

    private static byte[] CopyBytes(byte[] bytes) => (byte[])bytes.Clone();
}
