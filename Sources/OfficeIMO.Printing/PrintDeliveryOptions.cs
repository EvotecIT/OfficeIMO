namespace OfficeIMO.Printing;

/// <summary>Two-sided printing.</summary>
public enum PrintDuplex {
    /// <summary>Keep the printer's configured duplex default.</summary>
    PrinterDefault,
    /// <summary>Print one side per sheet.</summary>
    SingleSided,
    /// <summary>Turn double-sided pages along the long edge.</summary>
    LongEdge,
    /// <summary>Turn double-sided pages along the short edge.</summary>
    ShortEdge
}

/// <summary>Printer, copies and device settings for a print job.</summary>
/// <remarks>
/// A setting the printer does not support is treated the same on Windows, CUPS and IPP: the job prints without it and
/// <see cref="PrintSubmission.IgnoredSettings"/> lists it. Set <see cref="RequireExactSettings"/> to refuse the job instead.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PrintDeliveryOptions {
    internal const string FallbackDocumentName = "OfficeIMO document";

    /// <summary>Installed queue name, an <c>ipp://</c> or <c>ipps://</c> printer URI, or null for the default printer.</summary>
    public string? PrinterName { get; set; }
    /// <summary>Job name shown in the printer queue, or null for the document's file name.</summary>
    public string? DocumentName { get; set; }
    /// <summary>Number of collated copies, from 1 through 100.</summary>
    public int Copies { get; set; } = 1;
    /// <summary>Two-sided printing, or the printer default.</summary>
    public PrintDuplex Duplex { get; set; }
    /// <summary>A <see cref="PrinterPaperSource.Id"/> from <see cref="PrinterCapabilities.PaperSources"/>, or null for the printer default.</summary>
    public string? PaperSourceId { get; set; }
    /// <summary>New local file a Windows file printer, such as Microsoft Print to PDF, writes. Other printers do not accept one.</summary>
    public string? OutputFilePath { get; set; }
    /// <summary>Highest resolution, from 72 through 600 DPI, used when sheets are sent as raster images. Defaults to 300.</summary>
    public double MaximumRasterDpi { get; set; } = 300;
    /// <summary>Sends grayscale jobs to IPP printers and CUPS queues as gray raster sheets, so the printout matches the preview pixel for pixel.</summary>
    /// <remarks>By default a printer that takes PDF and converts it to monochrome itself receives the vector PDF, which is much faster and keeps text
    /// sharp, but its light fills and gray tones can differ from the preview.</remarks>
    public bool RasterizeGrayscale { get; set; }
    /// <summary>Finishing operations, such as stapling, punching or folding. <see cref="PrinterCapabilities.Finishings"/> lists what a printer offers.</summary>
    public IList<PrintFinishing> Finishings { get; set; } = new List<PrintFinishing>();
    /// <summary>Print quality, or the printer default.</summary>
    public PrintQuality Quality { get; set; }
    /// <summary>A <see cref="PrinterMediaType.Id"/> from <see cref="PrinterCapabilities.MediaTypes"/>, such as <c>photographic-glossy</c>, or null for the printer default.</summary>
    public string? MediaTypeId { get; set; }
    /// <summary>Prints to the edge of the paper. Sheets keep the layout's margins; set those to zero for full-bleed content.</summary>
    public bool Borderless { get; set; }
    /// <summary>
    /// Sends a Windows queue's job as PDF straight to its printer over <c>ipps://</c> when the printer answers there, accepts PDF and supports every
    /// requested setting; otherwise the job goes through the queue as usual. Other printers ignore it.
    /// </summary>
    /// <remarks>A job sent this way does not appear in the Windows queue, and the receipt names the printer URI. Jobs that name a paper source, media type
    /// or output file always use the queue.</remarks>
    public bool PreferDirectDelivery { get; set; }
    /// <summary>Refuses the job, before anything is sent, when the printer does not support a requested setting or cannot confirm that it does.</summary>
    public bool RequireExactSettings { get; set; }

    internal bool HasMediaOptions => MediaTypeId is not null || Borderless || PaperSourceId is not null;
    /// <summary>The resolved printer; <see cref="PrintServiceExtensions.ResolveAsync"/> fills in the default one.</summary>
    internal string Printer => PrinterName ?? throw new InvalidOperationException("The printer name was not resolved.");
    internal string JobName => DocumentName ?? FallbackDocumentName;

    /// <summary>A validated copy that later changes to these options do not affect.</summary>
    internal PrintDeliveryOptions Snapshot() {
        if (PrinterName is not null) {
            if (string.IsNullOrWhiteSpace(PrinterName) || PrinterName.IndexOf('\0') >= 0)
                throw new ArgumentException("The printer name is invalid. Use null for the default printer.", nameof(PrinterName));
            _ = PrinterAddress.TryGetIppUri(PrinterName, nameof(PrinterName), out _);
        }
        if (DocumentName is not null && (string.IsNullOrWhiteSpace(DocumentName) || DocumentName.IndexOf('\0') >= 0))
            throw new ArgumentException("The document name is invalid. Use null for the document's file name.", nameof(DocumentName));
        if (Copies is < 1 or > 100) throw new ArgumentOutOfRangeException(nameof(Copies));
        if (!OfficeRuntimeCompatibility.IsDefined(Duplex)) throw new ArgumentOutOfRangeException(nameof(Duplex));
        if (!OfficeRuntimeCompatibility.IsFinite(MaximumRasterDpi) || MaximumRasterDpi is < 72 or > 600) throw new ArgumentOutOfRangeException(nameof(MaximumRasterDpi));
        if (PaperSourceId is not null && (string.IsNullOrWhiteSpace(PaperSourceId) || PaperSourceId.Length > 256 || PaperSourceId.Any(char.IsControl)))
            throw new ArgumentException("The paper-source identifier is invalid.", nameof(PaperSourceId));
        if (MediaTypeId is not null && (string.IsNullOrWhiteSpace(MediaTypeId) || MediaTypeId.Length > 255 || MediaTypeId.Any(char.IsControl)))
            throw new ArgumentException("The media-type identifier is invalid.", nameof(MediaTypeId));
        if (OutputFilePath is not null && string.IsNullOrWhiteSpace(OutputFilePath)) throw new ArgumentException("The output path is invalid.", nameof(OutputFilePath));
        if (!OfficeRuntimeCompatibility.IsDefined(Quality)) throw new ArgumentOutOfRangeException(nameof(Quality));
        PrintFinishing[] finishings = (Finishings ?? new List<PrintFinishing>()).Distinct().ToArray();
        if (finishings.Length > 32) throw new ArgumentException("At most 32 finishing operations can be requested.", nameof(Finishings));
        foreach (PrintFinishing finishing in finishings)
            if (!OfficeRuntimeCompatibility.IsDefined(finishing)) throw new ArgumentOutOfRangeException(nameof(Finishings));
        var copy = (PrintDeliveryOptions)MemberwiseClone();
        copy.Finishings = finishings.ToList();
        return copy;
    }
}
