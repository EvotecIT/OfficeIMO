using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher;

/// <summary>Image settings for Publisher pages. Pages are measured in points; <see cref="OfficeImageExportOptions.Scale"/> 1 is 96 DPI.</summary>
public sealed class PublisherImageExportOptions : OfficeImageExportOptions {
    /// <summary>Creates Publisher image options with the shared defaults.</summary>
    public PublisherImageExportOptions() {
    }

    /// <summary>
    /// Unit written on the SVG root width and height. <see cref="OfficeSvgSizeUnit.Pixel"/> (the default) writes CSS pixels;
    /// <see cref="OfficeSvgSizeUnit.Point"/> writes points at the same physical size, so <see cref="OfficeImageExportOptions.Scale"/> 1
    /// gives the page's own size in points. Raster formats ignore it.
    /// </summary>
    public OfficeSvgSizeUnit SvgSizeUnit { get; set; } = OfficeSvgSizeUnit.Pixel;

    /// <summary>
    /// Optional prefix for the resource IDs (gradients, clip paths, fonts) in SVG output, so several pages can be inlined in one
    /// HTML document. ASCII letters, digits, '-', '_', '.' and ':' only. Raster formats ignore it.
    /// </summary>
    public string? SvgResourceIdPrefix { get; set; }

    /// <summary>Publisher pages use 72 points per inch.</summary>
    protected override double LogicalUnitsPerInch => 72D;

    /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
    public new PublisherImageExportOptions Clone() => (PublisherImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = CopyImageExportOptionsTo(new PublisherImageExportOptions());
        copy.SvgSizeUnit = SvgSizeUnit;
        copy.SvgResourceIdPrefix = SvgResourceIdPrefix;
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (!Enum.IsDefined(typeof(OfficeSvgSizeUnit), SvgSizeUnit)) throw new ArgumentOutOfRangeException(nameof(SvgSizeUnit));
        string? prefix = SvgResourceIdPrefix;
        if (prefix == null) return;
        foreach (char character in prefix) {
            if ((character >= 'a' && character <= 'z') || (character >= 'A' && character <= 'Z') || (character >= '0' && character <= '9')
                || character == '-' || character == '_' || character == '.' || character == ':') continue;
            throw new ArgumentException("An SVG resource ID prefix can contain only ASCII letters, digits, '-', '_', '.' and ':'.", nameof(SvgResourceIdPrefix));
        }
    }
}
