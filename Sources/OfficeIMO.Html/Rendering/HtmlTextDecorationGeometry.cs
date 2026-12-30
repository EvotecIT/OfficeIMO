using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>Which glyphs a line leaves room for, from text-decoration-skip-ink.</summary>
internal enum HtmlDecorationInkSkipping {
    /// <summary>All but ideographs, kana, hangul and emoji.</summary>
    Auto,
    None,
    All
}

/// <summary>Size and place of the lines that a box draws with its text and with the inline boxes inside it.</summary>
internal sealed record HtmlTextDecorationGeometry {
    private HtmlTextDecorationGeometry(double thickness, double underlineOffset, double baselineOffset, OfficeColor lineThroughColor, bool isExplicit) {
        Thickness = thickness;
        UnderlineOffset = underlineOffset;
        BaselineOffset = baselineOffset;
        LineThroughColor = lineThroughColor;
        IsExplicit = isExplicit;
    }

    internal double Thickness { get; }
    /// <summary>Distance from the baseline of the declaring box down to the top of its underline.</summary>
    internal double UnderlineOffset { get; }
    /// <summary>Shift of the declaring box's baseline from the baseline of the line, as in a superscript.</summary>
    internal double BaselineOffset { get; }
    internal OfficeColor LineThroughColor { get; }
    /// <summary>CSS asks for more than the automatic underline or line-through.</summary>
    internal bool IsExplicit { get; }

    /// <summary>
    /// Automatic lines are as thick and as far from the text as browsers print them: a tenth of the font size in whole
    /// pixels, below a gap of half that.
    /// </summary>
    internal static HtmlTextDecorationGeometry Create(double fontSize, double baselineOffset, OfficeColor lineThroughColor,
        double? thickness = null, double? underlineOffset = null, bool overline = false) {
        const double tolerance = 0.000001D;
        double line = thickness ?? fontSize / 10D;
        return new HtmlTextDecorationGeometry(
            Math.Max(1D, thickness ?? Math.Floor(line + tolerance)),
            underlineOffset ?? Math.Max(1D, Math.Ceiling(line / 2D - tolerance)),
            baselineOffset, lineThroughColor, thickness.HasValue || underlineOffset.HasValue || overline);
    }
}
