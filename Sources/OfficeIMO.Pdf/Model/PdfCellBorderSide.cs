namespace OfficeIMO.Pdf;

/// <summary>
/// Describes one side of a table cell border.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfCellBorderSide {
    private global::OfficeIMO.OfficeLength _width = global::OfficeIMO.OfficeLength.Points(0.5);

    /// <summary>Border color. Set to null for no border on this side.</summary>
    public global::OfficeIMO.OfficeColor? Color { get; set; }

    /// <summary>Border stroke width as a physical length.</summary>
    public global::OfficeIMO.OfficeLength Width {
        get => _width;
        set {
            if (value.ToPoints() < 0 || double.IsNaN(value.ToPoints()) || double.IsInfinity(value.ToPoints())) {
                throw new System.ArgumentException("Table cell border widths must be non-negative finite values.", nameof(Width));
            }

            _width = value;
        }
    }

    /// <summary>Border stroke dash style.</summary>
    public OfficeIMO.Drawing.OfficeStrokeDashStyle DashStyle { get; set; }

    /// <summary>Border line style.</summary>
    public PdfCellBorderLineStyle LineStyle { get; set; }

    // Layout metadata belongs to the prepared table snapshot, not authored style.
    internal bool CenteredPair { get; set; }

    // Dash and gap lengths as multiples of the width, in place of the preset for the dash style.
    internal double[]? DashPattern { get; set; }

    // How far above the edge between two rows a horizontal side is painted, where a thicker one shares that edge.
    internal double PaintRise { get; set; }

    /// <summary>
    /// The widths of a compound line's strokes and of the gaps between them, from the top down or from the left. Their number is
    /// odd. The line style is then <see cref="PdfCellBorderLineStyle.TwoLine"/>, and the width is that of the strokes a plain renderer shows.
    /// </summary>
    internal double[]? Strokes { get; set; }

    // The color of each stroke in the order of the strokes, where they differ from the color of the side.
    internal global::OfficeIMO.OfficeColor[]? StrokeColors { get; set; }

    // The pattern a side of a page border shows instead of lines. The width is then the thickness of the whole pattern.
    internal PdfPageBorderOrnament? Ornament { get; set; }

    // Whether the side lies between two cells instead of on the edge of the table. Known only in a prepared snapshot of a table with compound lines.
    internal bool Interior { get; set; }

    // The number of the source line style among the styles that can meet on a shared edge, see Outranks.
    internal int? StyleRank { get; set; }

    internal const int SingleRank = 1, DoubleRank = 3, DottedRank = 6, DashedRank = 7;

    private int EffectiveStyleRank => StyleRank ?? (LineStyle == PdfCellBorderLineStyle.TwoLine ? DoubleRank : DashStyle switch {
        OfficeIMO.Drawing.OfficeStrokeDashStyle.Dot => DottedRank,
        OfficeIMO.Drawing.OfficeStrokeDashStyle.Dash => DashedRank,
        _ => SingleRank
    });

    /// <summary>
    /// Whether this side is the one shown where two cells ask for different lines on their shared edge. As in Word, any
    /// line wins over a dashed one and a dashed one over a dotted one. Otherwise the number of the style times the width
    /// decides, then the later style, then the darker color.
    /// </summary>
    internal bool Outranks(PdfCellBorderSide other) {
        static int Order(int style) => style == DottedRank ? 0 : style == DashedRank ? 1 : 2;
        int rank = EffectiveStyleRank, otherRank = other.EffectiveStyleRank;
        if (Order(rank) != Order(otherRank)) return Order(rank) > Order(otherRank);
        double difference = rank * Width.ToPoints() - otherRank * other.Width.ToPoints();
        if (Math.Abs(difference) > .001D) return difference > 0D;
        if (rank != otherRank) return rank > otherRank;
        return Color is { } color && other.Color is { } otherColor && IsDarker(color, otherColor);
    }

    /// <summary>Whether the first color is the one shown where two lines differ in nothing else.</summary>
    internal static bool IsDarker(OfficeColor color, OfficeColor otherColor) {
        int brightness = color.R + color.B + 2 * color.G, otherBrightness = otherColor.R + otherColor.B + 2 * otherColor.G;
        if (brightness != otherBrightness) return brightness < otherBrightness;
        return color.B + 2 * color.G < otherColor.B + 2 * otherColor.G;
    }

    internal double PaintThickness => Color.HasValue && Width.ToPoints() > 0D
        ? Width.ToPoints() + (LineStyle == PdfCellBorderLineStyle.TwoLine ? PairGap : 0D) : 0D;

    // The least distance between the centers of two lines. Word keeps thin lines closer together than the default.
    internal double MinimumPairGap { get; set; } = 1D;

    internal double PairGap => Strokes != null ? Strokes.Sum() - Width.ToPoints() : Math.Max(Width.ToPoints() * 2D, MinimumPairGap);

    /// <summary>The strokes and gaps of the side, also for a single line and for the default double line.</summary>
    internal double[] GetStrokes() {
        if (Strokes != null) return Strokes;
        double width = Width.ToPoints();
        return LineStyle == PdfCellBorderLineStyle.TwoLine ? new[] { width, PairGap - width, width } : new[] { width };
    }

    internal static double DoubleTrackGap(double width) => Math.Max(width * 2D, 1D);

    /// <summary>Creates a copy of this table cell border side.</summary>
    public PdfCellBorderSide Clone() => new PdfCellBorderSide {
        Color = Color,
        Width = Width,
        DashStyle = DashStyle,
        LineStyle = LineStyle,
        CenteredPair = CenteredPair,
        MinimumPairGap = MinimumPairGap,
        DashPattern = DashPattern,
        PaintRise = PaintRise,
        Strokes = Strokes,
        StrokeColors = StrokeColors,
        Ornament = Ornament,
        Interior = Interior,
        StyleRank = StyleRank
    };
}
