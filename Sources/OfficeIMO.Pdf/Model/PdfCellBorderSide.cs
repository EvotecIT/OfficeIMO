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

    // Where the source line style stands among the styles that can meet on a shared edge, see Outranks.
    internal int? StyleRank { get; set; }

    internal const int DottedRank = 1, DashedRank = 2, SingleRank = 3, ThickRank = 4, DoubleRank = 5;

    private int EffectiveStyleRank => StyleRank ?? (LineStyle == PdfCellBorderLineStyle.TwoLine ? DoubleRank : DashStyle switch {
        OfficeIMO.Drawing.OfficeStrokeDashStyle.Dot => DottedRank,
        OfficeIMO.Drawing.OfficeStrokeDashStyle.Dash => DashedRank,
        _ => SingleRank
    });

    /// <summary>
    /// Whether this side is the one shown where two cells ask for different lines on their shared edge. A compound
    /// line wins over a single one of any width, a single over a dashed and a dashed over a dotted one. Otherwise the
    /// wider line wins, then the later style, then the darker color.
    /// </summary>
    internal bool Outranks(PdfCellBorderSide other) {
        int rank = EffectiveStyleRank, otherRank = other.EffectiveStyleRank;
        int low = Math.Min(rank, otherRank), high = Math.Max(rank, otherRank);
        if (low != high && (low < SingleRank || low == SingleRank && high > ThickRank)) return rank > otherRank;
        double difference = Width.ToPoints() - other.Width.ToPoints();
        if (Math.Abs(difference) > .001D) return difference > 0D;
        if (rank != otherRank) return rank > otherRank;
        if (Color is not { } color || other.Color is not { } otherColor) return false;
        int brightness = color.R + color.B + 2 * color.G, otherBrightness = otherColor.R + otherColor.B + 2 * otherColor.G;
        if (brightness != otherBrightness) return brightness < otherBrightness;
        return color.B + 2 * color.G < otherColor.B + 2 * otherColor.G;
    }

    internal double PaintThickness => Color.HasValue && Width.ToPoints() > 0D
        ? Width.ToPoints() + (LineStyle == PdfCellBorderLineStyle.TwoLine ? PairGap : 0D) : 0D;

    // The least distance between the centers of two lines. Word keeps thin lines closer together than the default.
    internal double MinimumPairGap { get; set; } = 1D;

    internal double PairGap => Math.Max(Width.ToPoints() * 2D, MinimumPairGap);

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
        StyleRank = StyleRank
    };
}
