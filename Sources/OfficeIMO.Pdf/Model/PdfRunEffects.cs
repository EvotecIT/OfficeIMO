namespace OfficeIMO.Pdf;

/// <summary>
/// A shadow of a run's glyphs. The offsets lead right and down and, like the blur, are in points. The alpha of the color is
/// the strength of the shadow.
/// </summary>
internal sealed record PdfRunSoftShadow(double OffsetX, double OffsetY, double Blur, global::OfficeIMO.OfficeColor Color);

/// <summary>A box around a run's text and the outline and shadow of its glyphs. Neighbouring runs with the same box share one frame.</summary>
internal sealed record PdfRunEffects {
    /// <summary>Color of the box around the text, or null for no box.</summary>
    internal global::OfficeIMO.OfficeColor? BorderColor { get; init; }

    /// <summary>Width in points of each line of the box.</summary>
    internal double BorderWidth { get; init; }

    internal OfficeIMO.Drawing.OfficeStrokeDashStyle BorderDashStyle { get; init; }

    internal PdfCellBorderLineStyle BorderLineStyle { get; init; }

    /// <summary>Whether the glyphs are drawn as hollow contours in the text color.</summary>
    internal bool Outline { get; init; }

    /// <summary>Whether a gray copy of the glyphs lies behind the text.</summary>
    internal bool Shadow { get; init; }

    /// <summary>A shadow with its own place, softness and color behind the text, or null for none.</summary>
    internal PdfRunSoftShadow? SoftShadow { get; init; }

    internal bool HasBorder => BorderColor.HasValue && BorderWidth > 0D;

    internal bool HasSameBorder(PdfRunEffects other) => HasBorder && other.HasBorder && BorderColor.Equals(other.BorderColor) &&
        BorderWidth == other.BorderWidth && BorderDashStyle == other.BorderDashStyle && BorderLineStyle == other.BorderLineStyle;

    internal PdfPanelBorder CreateBorder() {
        var border = new PdfPanelBorder {
            Color = BorderColor,
            Width = global::OfficeIMO.OfficeLength.Points(BorderWidth),
            DashStyle = BorderDashStyle,
            LineStyle = BorderLineStyle
        };
        // The lines lie outside the box, so they never cover the text.
        border.Offset = global::OfficeIMO.OfficeLength.Points(border.PairOffset + BorderWidth / 2D);
        return border;
    }
}
