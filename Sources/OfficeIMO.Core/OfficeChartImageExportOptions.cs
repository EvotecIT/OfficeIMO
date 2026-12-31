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
[PowerForge.Fluent.Fluent]
public sealed class OfficeChartImageExportOptions : OfficeImageExportOptions {
    /// <summary>Creates chart image options with the defaults.</summary>
    public OfficeChartImageExportOptions() { }

    /// <summary>
    /// Creates chart image options that start from the shared image settings of another export, such as the sheet or slide options that
    /// selected the chart: format, scale, quality, fonts, limits and output policy. The chart's own width and height stay unset.
    /// </summary>
    /// <param name="shared">The options to copy the shared settings from.</param>
    public OfficeChartImageExportOptions(OfficeImageExportOptions shared) {
        ArgumentNullException.ThrowIfNull(shared);
        shared.CopySharedImageExportOptionsTo(this);
    }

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

    /// <summary>Charts are laid out in points, as in their documents, so text and lines keep their size beside the frame.</summary>
    protected override double LogicalUnitsPerInch => 72D;

    /// <inheritdoc />
    internal override bool FormatsCultureValues => true;

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (PageSelector != null) throw new ArgumentException("A chart export produces one image, so PageSelector must stay null.", nameof(PageSelector));
        if (Width is < 1) throw new ArgumentOutOfRangeException(nameof(Width), "Chart image width must be positive.");
        if (Height is < 1) throw new ArgumentOutOfRangeException(nameof(Height), "Chart image height must be positive.");
    }
}
