namespace OfficeIMO.Excel {
    /// <summary>One border edge of a cell style: its line style and optional colour.</summary>
    public readonly struct ExcelBorderLine : IEquatable<ExcelBorderLine> {
        /// <summary>Creates a border edge.</summary>
        /// <param name="style">Line style.</param>
        /// <param name="color">Optional literal or theme colour; null leaves Excel's automatic colour.</param>
        public ExcelBorderLine(ExcelBorderStyle style, OfficeColor? color = null) {
            Style = style;
            Color = color;
        }

        /// <summary>Line style.</summary>
        public ExcelBorderStyle Style { get; }

        /// <summary>Optional literal or theme colour; null leaves Excel's automatic colour.</summary>
        public OfficeColor? Color { get; }

        /// <inheritdoc />
        public bool Equals(ExcelBorderLine other) => Style == other.Style && Nullable.Equals(Color, other.Color);

        /// <inheritdoc />
        public override bool Equals(object? obj) => obj is ExcelBorderLine other && Equals(other);

        /// <inheritdoc />
        public override int GetHashCode() => ((int)Style * 397) ^ Color.GetHashCode();

        /// <summary>Compares two border edges.</summary>
        public static bool operator ==(ExcelBorderLine left, ExcelBorderLine right) => left.Equals(right);

        /// <summary>Compares two border edges.</summary>
        public static bool operator !=(ExcelBorderLine left, ExcelBorderLine right) => !left.Equals(right);
    }
}
