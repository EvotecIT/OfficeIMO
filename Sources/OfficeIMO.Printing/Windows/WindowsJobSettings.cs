using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

/// <summary>The settings a Windows job is printed with: the request, less whatever the driver turns out not to support.</summary>
internal sealed class WindowsJobSettings {
    private readonly List<PrintFinishing> _finishings;
    private readonly List<OfficePageSize> _ignoredPapers = new();

    private WindowsJobSettings(PrintDeliveryOptions options, PrintPlan plan) {
        Ignored = new IgnoredPrintSettings(options, plan);
        _finishings = options.Finishings.ToList();
        Duplex = options.Duplex;
        PaperSourceId = options.PaperSourceId;
        MediaTypeId = options.MediaTypeId;
        Quality = options.Quality;
        Borderless = options.Borderless;
    }

    internal IgnoredPrintSettings Ignored { get; }
    internal IReadOnlyList<PrintFinishing> Finishings => _finishings;
    internal PrintDuplex Duplex { get; private set; }
    internal string? PaperSourceId { get; private set; }
    internal string? MediaTypeId { get; private set; }
    internal PrintQuality Quality { get; private set; }
    internal bool Borderless { get; private set; }

    /// <summary>
    /// Leaves out what the driver does not report: finishings and borderless printing missing from the queue's PrintCapabilities, trays and
    /// media types it does not list, and paper that is neither listed nor within its custom-size extents.
    /// </summary>
    internal static WindowsJobSettings Resolve(PrintDeliveryOptions options, PrinterCapabilities capabilities, PrintPlan plan) {
        var settings = new WindowsJobSettings(options, plan);
        foreach (PrintFinishing finishing in options.Finishings.Where(finishing => !capabilities.Finishings.Contains(finishing))) settings.Drop(finishing);
        if (options.Borderless && capabilities.SupportsBorderless != true) settings.Drop(PrintSettingKind.Borderless);
        // A printer without duplexing prints single-sided anyway, and its driver has no field to ask in.
        if (options.Duplex == PrintDuplex.SingleSided && capabilities.SupportsDuplex == false) settings.Duplex = PrintDuplex.PrinterDefault;
        if (options.Duplex is PrintDuplex.LongEdge or PrintDuplex.ShortEdge && capabilities.SupportsDuplex == false) settings.Drop(PrintSettingKind.Duplex);
        if (options.PaperSourceId is not null && !capabilities.PaperSources.Any(source => source.Id == options.PaperSourceId)) settings.Drop(PrintSettingKind.PaperSource);
        if (options.MediaTypeId is not null && !capabilities.MediaTypes.Any(type => type.Id == options.MediaTypeId)) settings.Drop(PrintSettingKind.MediaType);
        if (capabilities.CustomMediaRanges.Count > 0) {
            // A standard DMPAPER code is encoded for any size, so only the driver's own list counts as support for a size outside its ranges.
            foreach (PrintSheet sheet in plan.Sheets)
                if (PdfPrinterMediaNames.Match(capabilities.Media, null, sheet.PaperSize) is null && !capabilities.CustomMediaRanges.Any(range => range.Contains(sheet.PaperSize)))
                    settings.DropPaper(sheet.PaperSize);
        }
        return settings;
    }

    /// <summary>Returns a setting to the printer's default and records it as ignored. Returns false when there is nothing to return.</summary>
    internal bool Drop(PrintSettingKind kind) {
        switch (kind) {
            case PrintSettingKind.Duplex when Duplex != PrintDuplex.PrinterDefault: Duplex = PrintDuplex.PrinterDefault; break;
            case PrintSettingKind.PaperSource when PaperSourceId is not null: PaperSourceId = null; break;
            case PrintSettingKind.MediaType when MediaTypeId is not null: MediaTypeId = null; break;
            case PrintSettingKind.Quality when Quality != PrintQuality.PrinterDefault: Quality = PrintQuality.PrinterDefault; break;
            case PrintSettingKind.Borderless when Borderless: Borderless = false; break;
            default: return false;
        }
        Ignored.Add(kind);
        return true;
    }

    internal void Drop(PrintFinishing finishing) {
        if (_finishings.Remove(finishing)) Ignored.Add(finishing);
    }

    internal void Drop(WindowsPrintTicket.Selection selection) {
        if (selection.Finishing is { } finishing) Drop(finishing);
        else Drop(selection.Kind);
    }

    /// <summary>Records a paper size the driver does not feed; the sheet is fitted onto whatever paper it does.</summary>
    internal void DropPaper(OfficePageSize paper) {
        if (IgnoresPaper(paper)) return;
        _ignoredPapers.Add(paper);
        Ignored.Add(PrintSettingKind.Paper, IgnoredPrintSettings.Describe(paper));
    }

    internal bool IgnoresPaper(OfficePageSize paper) => _ignoredPapers.Any(item => WindowsPrinterSettings.SamePaper(item, paper));

    /// <summary>The request for one run of sheets, with the print quality left out when a print ticket already carries it.</summary>
    internal WindowsPrinterSettings.DevModeRequest Request(OfficePageSize paper, short copies, PrinterCapabilities capabilities, bool ticketCarriesQuality) =>
        new(paper, IgnoresPaper(paper) ? WindowsPrinterSettings.DriverPaperCode : WindowsPrinterSettings.ResolvePaperCode(paper, capabilities.Media),
            Duplex, PaperSourceId, copies, ticketCarriesQuality ? PrintQuality.PrinterDefault : Quality, MediaTypeId);
}
