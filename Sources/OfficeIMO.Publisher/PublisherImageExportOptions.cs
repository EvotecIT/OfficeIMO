using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher;

/// <summary>Image settings for Publisher pages. Pages are measured in points; <see cref="OfficeImageExportOptions.Scale"/> 1 is 96 DPI.</summary>
public sealed class PublisherImageExportOptions : OfficeImageExportOptions {
    /// <summary>Creates Publisher image options with the shared defaults.</summary>
    public PublisherImageExportOptions() {
    }

    /// <summary>Publisher pages use 72 points per inch.</summary>
    protected override double LogicalUnitsPerInch => 72D;

    /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
    public new PublisherImageExportOptions Clone() => (PublisherImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        return CopyImageExportOptionsTo(new PublisherImageExportOptions());
    }
}
