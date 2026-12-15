using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

/// <summary>A paper size reported by a printer queue.</summary>
/// <param name="Id">Provider identifier: a Windows paper code or a CUPS media keyword.</param>
/// <param name="Name">Driver-supplied display name.</param>
/// <param name="Size">Portrait paper dimensions, or null when the provider does not state them.</param>
public sealed record PrinterMedia(string Id, string Name, OfficePageSize? Size) {
    /// <inheritdoc />
    public override string ToString() => Name;
}

/// <summary>A printer resolution in dots per inch.</summary>
public sealed record PrinterDpi(int HorizontalDpi, int VerticalDpi) {
    /// <inheritdoc />
    public override string ToString() => HorizontalDpi == VerticalDpi ? HorizontalDpi + " dpi" : HorizontalDpi + "x" + VerticalDpi + " dpi";
}

/// <summary>An input tray.</summary>
/// <param name="Id">Identifier for <see cref="PrintDeliveryOptions.PaperSourceId"/>.</param>
/// <param name="Name">Display name.</param>
public sealed record PrinterPaperSource(string Id, string Name) {
    /// <inheritdoc />
    public override string ToString() => Name;
}

/// <summary>Media, trays and features a printer queue reports. Null values mean the queue does not say.</summary>
public sealed class PrinterCapabilities {
    /// <summary>Queue name.</summary>
    public required string PrinterName { get; init; }
    /// <summary>Supported paper sizes in driver order.</summary>
    public IReadOnlyList<PrinterMedia> Media { get; init; } = [];
    /// <summary>The queue's default paper, when reported.</summary>
    public PrinterMedia? DefaultMedia { get; init; }
    /// <summary>Paper sources; pass an <see cref="PrinterPaperSource.Id"/> as <see cref="PrintDeliveryOptions.PaperSourceId"/>.</summary>
    public IReadOnlyList<PrinterPaperSource> PaperSources { get; init; } = [];
    /// <summary>Whether two-sided printing is available.</summary>
    public bool? SupportsDuplex { get; init; }
    /// <summary>Whether the device prints in color.</summary>
    public bool? SupportsColor { get; init; }
    /// <summary>Whether the queue or driver produces collated copies itself.</summary>
    public bool? SupportsCollation { get; init; }
    /// <summary>Highest copy count the driver produces itself.</summary>
    public int? MaximumCopies { get; init; }
    /// <summary>Supported resolutions.</summary>
    public IReadOnlyList<PrinterDpi> Resolutions { get; init; } = [];
    /// <summary>Finishing operations the printer offers; empty when it offers none or does not say.</summary>
    public IReadOnlyList<PrintFinishing> Finishings { get; init; } = [];
    /// <summary>Print qualities the printer offers; empty when it does not list them. Windows lists those in the driver's print ticket; a driver that keeps quality only in DEVMODE is asked at submission.</summary>
    public IReadOnlyList<PrintQuality> Qualities { get; init; } = [];
    /// <summary>Media types; pass a <see cref="PrinterMediaType.Id"/> as <see cref="PrintDeliveryOptions.MediaTypeId"/>.</summary>
    public IReadOnlyList<PrinterMediaType> MediaTypes { get; init; } = [];
    /// <summary>Paper-size ranges accepted besides <see cref="Media"/>, such as custom cut sheets and roll media.</summary>
    public IReadOnlyList<PrinterCustomMediaRange> CustomMediaRanges { get; init; } = [];
    /// <summary>Whether the printer prints to the edge of the paper (zero margins).</summary>
    public bool? SupportsBorderless { get; init; }
    /// <summary>Document formats an IPP printer or CUPS queue accepts, such as <c>application/pdf</c>, <c>image/pwg-raster</c>, <c>image/urf</c> or <c>application/PCLm</c>.</summary>
    public IReadOnlyList<string> DocumentFormats { get; init; } = [];
}
