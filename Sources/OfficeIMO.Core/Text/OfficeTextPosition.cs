using System.Globalization;

namespace OfficeIMO;

/// <summary>
/// A location in decoded text, such as a YAML or TOML document. Offsets count UTF-16 code units from the start of the
/// text; a byte-order mark consumed while decoding a stream is not part of the text. Lines and columns are one-based,
/// and columns count UTF-16 code units from the start of the line.
/// </summary>
public readonly struct OfficeTextPosition : IEquatable<OfficeTextPosition> {
    /// <summary>Creates a position from its zero-based offset and one-based line and column.</summary>
    public OfficeTextPosition(long offset, int line, int column) {
        Offset = offset;
        Line = line;
        Column = column;
    }

    /// <summary>Zero-based offset in UTF-16 code units.</summary>
    public long Offset { get; }

    /// <summary>One-based line number.</summary>
    public int Line { get; }

    /// <summary>One-based column, in UTF-16 code units.</summary>
    public int Column { get; }

    /// <inheritdoc />
    public bool Equals(OfficeTextPosition other) => Offset == other.Offset && Line == other.Line && Column == other.Column;

    /// <inheritdoc />
    public override bool Equals(object? obj) => obj is OfficeTextPosition other && Equals(other);

    /// <inheritdoc />
    public override int GetHashCode() => unchecked((int)Offset * 397 ^ Line * 31 ^ Column);

    /// <summary>Returns <c>line:column</c>.</summary>
    public override string ToString() => Line.ToString(CultureInfo.InvariantCulture) + ":" + Column.ToString(CultureInfo.InvariantCulture);

    /// <summary>Whether two positions are equal.</summary>
    public static bool operator ==(OfficeTextPosition left, OfficeTextPosition right) => left.Equals(right);

    /// <summary>Whether two positions differ.</summary>
    public static bool operator !=(OfficeTextPosition left, OfficeTextPosition right) => !left.Equals(right);
}
