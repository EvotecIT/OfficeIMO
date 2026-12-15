using global::ChartForgeX;
using global::ChartForgeX.Primitives;
using global::ChartForgeX.Rendering;
using global::ChartForgeX.Themes;

namespace OfficeIMO.ChartForgeX;

/// <summary>Coordinates chart preparation and document text through a point-based typography scale.</summary>
/// <remarks>Prepare at the intended placement size for readable labels. Resizing an already prepared artifact scales its text instead of reflowing it.</remarks>
public sealed class OfficeVisualDocumentStyle {
    private const double PointsPerPixel = 0.75D;

    /// <summary>Gets the shared Arial document style with 18-point headings and 11.25-point chart labels.</summary>
    public static OfficeVisualDocumentStyle Default { get; } = new OfficeVisualDocumentStyle();

    /// <summary>Creates an immutable document typography style.</summary>
    /// <param name="fontFamily">Font family used by chart preparation and document text.</param>
    /// <param name="headingSize">Heading size. Defaults to 18 points.</param>
    /// <param name="captionSize">Caption size. Defaults to 11 points.</param>
    /// <param name="labelSize">Chart axis, legend and data-label size. Defaults to 11.25 points.</param>
    /// <param name="subtitleSize">Chart subtitle size. Defaults to 12 points.</param>
    public OfficeVisualDocumentStyle(string fontFamily = "Arial", OfficeLength? headingSize = null,
        OfficeLength? captionSize = null, OfficeLength? labelSize = null, OfficeLength? subtitleSize = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(fontFamily);
        FontFamily = fontFamily;
        HeadingSize = Positive(headingSize ?? OfficeLength.Points(18D), nameof(headingSize));
        CaptionSize = Positive(captionSize ?? OfficeLength.Points(11D), nameof(captionSize));
        LabelSize = Positive(labelSize ?? OfficeLength.Points(11.25D), nameof(labelSize));
        SubtitleSize = Positive(subtitleSize ?? OfficeLength.Points(12D), nameof(subtitleSize));
    }

    /// <summary>Gets the font family used by chart preparation and document text.</summary>
    public string FontFamily { get; }
    /// <summary>Gets the heading size.</summary>
    public OfficeLength HeadingSize { get; }
    /// <summary>Gets the caption size.</summary>
    public OfficeLength CaptionSize { get; }
    /// <summary>Gets the chart axis, legend and data-label size.</summary>
    public OfficeLength LabelSize { get; }
    /// <summary>Gets the chart subtitle size.</summary>
    public OfficeLength SubtitleSize { get; }

    /// <summary>Creates a ChartForgeX context at the intended document size, using this typography and the shared paired palette. Padding is at most 18 points and scales down to a quarter of the shorter side for compact charts.</summary>
    /// <param name="width">Intended document width. Defaults to 450 points.</param>
    /// <param name="height">Intended document height. Defaults to 270 points.</param>
    /// <param name="themeMode">Light or dark paired palette.</param>
    /// <param name="frame">Optional title, subtitle, legend and surface configuration.</param>
    /// <param name="theme">Optional palette and geometry. This style supplies its typography.</param>
    public VisualRenderContext CreateContext(OfficeLength? width = null, OfficeLength? height = null,
        ThemeMode themeMode = ThemeMode.Light, VisualFrame? frame = null, VisualTheme? theme = null) {
        double widthPoints = Positive(width ?? OfficeLength.Points(450D), nameof(width)).ToPoints();
        double heightPoints = Positive(height ?? OfficeLength.Points(270D), nameof(height)).ToPoints();
        double label = LabelSize.ToPoints() / PointsPerPixel;
        var typography = new VisualTypography(FontFamily, HeadingSize.ToPoints() / PointsPerPixel,
            SubtitleSize.ToPoints() / PointsPerPixel, label, label, label);
        return new VisualRenderContext(
            new VisualLayoutOptions(new VisualSize(widthPoints / PointsPerPixel, heightPoints / PointsPerPixel),
                padding: Math.Min(18D, Math.Min(widthPoints, heightPoints) / 4D) / PointsPerPixel),
            (theme ?? VisualTheme.Graphite()).WithTypography(typography), themeMode, frame);
    }

    private static OfficeLength Positive(OfficeLength value, string name) {
        if (value <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(name);
        return value;
    }
}
