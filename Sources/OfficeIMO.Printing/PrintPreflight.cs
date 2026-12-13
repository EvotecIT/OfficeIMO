namespace OfficeIMO.Printing;

/// <summary>How a printer was checked without sending the document.</summary>
public enum PrintValidation {
    /// <summary>Only the reported capabilities were compared; the printer did not validate the job.</summary>
    Capabilities,
    /// <summary>The Windows driver accepted the requested device mode.</summary>
    WindowsDriver,
    /// <summary>The printer answered an IPP Validate-Job request.</summary>
    IppValidateJob
}

/// <summary>A printable rectangle in points, measured from the top left of the paper.</summary>
/// <param name="Left">Distance from the left edge.</param>
/// <param name="Top">Distance from the top edge.</param>
/// <param name="Width">Printable width.</param>
/// <param name="Height">Printable height.</param>
public sealed record PrintArea(double Left, double Top, double Width, double Height);

/// <summary>What a printer said about a job before anything was printed. It cannot guarantee the physical output.</summary>
public sealed class PrintPreflight {
    /// <summary>Queue name or printer URI that was checked.</summary>
    public required string Destination { get; init; }
    /// <summary>How the printer was checked.</summary>
    public PrintValidation Validation { get; init; }
    /// <summary>Whether the job can be submitted. False when the printer refused it, or when exact settings are required and not confirmed.</summary>
    public required bool CanSubmit { get; init; }
    /// <summary>Selected document pages per copy.</summary>
    public int SelectedPages { get; init; }
    /// <summary>Printed sides per copy, excluding blank backs.</summary>
    public int PrintedSides { get; init; }
    /// <summary>Requested collated copies.</summary>
    public int Copies { get; init; } = 1;
    /// <summary>Estimated sheets of paper per copy, or null when the printer does not report whether it prints on both sides.</summary>
    public int? PhysicalSheets { get; init; }
    /// <summary>Estimated sheets of paper across all copies, or null when either number is unknown.</summary>
    public long? TotalPhysicalSheets => Settings.Any(setting => setting is { Kind: PrintSettingKind.Copies, IsIgnored: true }) ? null : (long?)PhysicalSheets * Copies;
    /// <summary>Unused back sides per copy under duplex.</summary>
    public int? BlankBacks { get; init; }
    /// <summary>The first sheet's printable area, if known.</summary>
    public PrintArea? PrintableArea { get; init; }
    /// <summary>Every requested setting, with the value the printer is expected to use and whether it ignores the request.</summary>
    public IReadOnlyList<PrintSetting> Settings { get; init; } = [];

    internal static PrintPreflight Create(PrintJob job, PrintDeliveryOptions options, string destination, PrintValidation validation,
        PrintDuplex duplex, IReadOnlyList<PrintSetting> ignored, PrintArea? area = null, bool refused = false) {
        int sides = job.Plan.Sheets.Count;
        bool? two = duplex == PrintDuplex.PrinterDefault ? null : duplex != PrintDuplex.SingleSided;
        var settings = new List<PrintSetting>();
        void Add(PrintSettingKind kind, string requested, string? effective = null) {
            if (ignored.FirstOrDefault(item => item.Kind == kind && (kind != PrintSettingKind.Finishing || item.Requested == requested)) is { } dropped)
                settings.Add(dropped with { Effective = dropped.Effective ?? effective });
            else
                settings.Add(new(kind, requested, effective ?? (validation == PrintValidation.Capabilities ? null : requested)));
        }
        string Requested(PrintSettingKind kind) => IgnoredPrintSettings.Describe(kind, options, job.Plan);
        if (duplex == PrintDuplex.PrinterDefault) {
            settings.Add(new(PrintSettingKind.Duplex, Requested(PrintSettingKind.Duplex), null, ignored.Any(item => item.Kind == PrintSettingKind.Duplex)));
        } else Add(PrintSettingKind.Duplex, Requested(PrintSettingKind.Duplex), duplex.ToString());
        Add(PrintSettingKind.Copies, Requested(PrintSettingKind.Copies));
        Add(PrintSettingKind.Paper, Requested(PrintSettingKind.Paper));
        if (options.PaperSourceId is not null) Add(PrintSettingKind.PaperSource, options.PaperSourceId);
        if (options.MediaTypeId is not null) Add(PrintSettingKind.MediaType, options.MediaTypeId);
        if (options.Borderless) Add(PrintSettingKind.Borderless, Requested(PrintSettingKind.Borderless));
        foreach (PrintFinishing finishing in options.Finishings) Add(PrintSettingKind.Finishing, finishing.ToString());
        if (options.Quality != PrintQuality.PrinterDefault) Add(PrintSettingKind.Quality, Requested(PrintSettingKind.Quality));
        if (job.Plan.ColorMode == PrintColorMode.Grayscale) Add(PrintSettingKind.Color, Requested(PrintSettingKind.Color));
        settings.AddRange(ignored.Where(item => item.Kind == PrintSettingKind.Other || !settings.Any(setting => setting.Kind == item.Kind)));
        return new PrintPreflight {
            Destination = destination, Validation = validation, Settings = settings.AsReadOnly(), PrintableArea = area,
            CanSubmit = !refused && (!options.RequireExactSettings || (validation != PrintValidation.Capabilities && ignored.Count == 0)),
            SelectedPages = job.Plan.SelectedPages.Count, PrintedSides = sides, Copies = options.Copies,
            PhysicalSheets = two is null ? null : two.Value ? (sides + 1) / 2 : sides,
            BlankBacks = two is null ? null : two.Value ? sides % 2 : 0
        };
    }
}

/// <summary>A composed job with a snapshot of its delivery settings. Use one for preview, preflight and printing.</summary>
public sealed class PreparedPrint {
    private readonly IPrintService _service;
    private readonly PrintDeliveryOptions _delivery;
    private volatile PrintPreflight? _checked;

    internal PreparedPrint(IPrintService service, PrintJob job, PrintDeliveryOptions delivery, OfficeConversionReport? conversion) {
        _service = service;
        Job = job;
        _delivery = delivery;
        Conversion = conversion;
    }

    /// <summary>The composed sheets; <see cref="PrintJob.RenderSheet"/> shows them exactly as they print.</summary>
    public PrintJob Job { get; }
    /// <summary>Name of the printer the job goes to, including the default printer when the request named none.</summary>
    public string PrinterName => _delivery.Printer;
    /// <summary>The conversion's fidelity report, or null when the document is printed without conversion.</summary>
    public OfficeConversionReport? Conversion { get; }

    /// <summary>Checks the printer and settings without sending the document.</summary>
    public async Task<PrintPreflight> PreflightAsync(CancellationToken cancellationToken = default) {
        PrintPreflight result = await _service.PreflightAsync(Job, _delivery.Snapshot(), cancellationToken).ConfigureAwait(false);
        _checked = result;
        return result;
    }

    /// <summary>Prints the prepared job. Each call submits it again.</summary>
    /// <exception cref="PrinterException">The job was not accepted, or the last preflight found that it cannot be submitted.</exception>
    public async Task<PrintResult> SubmitAsync(CancellationToken cancellationToken = default) {
        PrintDeliveryOptions options = _delivery.Snapshot();
        if (_checked is { } check) {
            if (!check.CanSubmit) throw PrinterException.Unsupported(check.Settings.Where(setting => setting.IsIgnored).ToArray());
            // The check went to the driver, so the job goes the same way.
            if (check.Validation == PrintValidation.WindowsDriver) options.PreferDirectDelivery = false;
        }
        PrintSubmission submission = await _service.SubmitAsync(Job, options, cancellationToken).ConfigureAwait(false);
        return new PrintResult(submission, Job.ContentKind, Job.Diagnostics, Conversion);
    }
}
