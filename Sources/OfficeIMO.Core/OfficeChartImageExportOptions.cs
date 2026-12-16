using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Options for rendering one native Word, Excel or PowerPoint chart as an image.
/// </summary>
/// <remarks>
/// The chart is drawn on its own, without the page, worksheet or slide around it. Scheme colors and series
/// without explicit colors resolve against the theme of the document that owns the chart. Chart-specific
/// rendering settings belong on this type so every chart owner reads them the same way.
/// </remarks>
public sealed class OfficeChartImageExportOptions : OfficeImageExportOptions {
    /// <summary>Output width in pixels. Null uses the width of the chart's frame or anchor in its document at <see cref="OfficeImageExportOptions.Scale"/>.</summary>
    public int? Width { get; set; }

    /// <summary>Output height in pixels. Null uses the height of the chart's frame or anchor in its document at <see cref="OfficeImageExportOptions.Scale"/>.</summary>
    public int? Height { get; set; }

    /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
    public new OfficeChartImageExportOptions Clone() => (OfficeChartImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        OfficeChartImageExportOptions clone = CopyImageExportOptionsTo(new OfficeChartImageExportOptions());
        clone.Width = Width;
        clone.Height = Height;
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (PageSelector != null) throw new ArgumentException("A chart export produces one image, so PageSelector must stay null.", nameof(PageSelector));
        if (Width is < 1) throw new ArgumentOutOfRangeException(nameof(Width), "Chart image width must be positive.");
        if (Height is < 1) throw new ArgumentOutOfRangeException(nameof(Height), "Chart image height must be positive.");
    }
}
