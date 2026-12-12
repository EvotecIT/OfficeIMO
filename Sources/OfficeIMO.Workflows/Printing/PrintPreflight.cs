namespace OfficeIMO.Workflows;

/// <summary>How the destination was checked without transmitting document content.</summary>
public enum PrintValidation {
    /// <summary>Capabilities only. The combination has not been validated.</summary>
    Capabilities,
    /// <summary>The Windows driver accepted the requested device mode.</summary>
    WindowsDriver,
    /// <summary>The destination answered IPP Validate-Job.</summary>
    IppValidateJob
}

/// <summary>First sheet's imageable rectangle in points from the top left of the paper.</summary>
public sealed record PrintArea(double Left, double Top, double Width, double Height);

/// <summary>Requested value and the expected value where known. Validation cannot guarantee physical output.</summary>
public sealed record PrintSetting(string Attribute, string Requested, string? Effective, bool Ignored);

/// <summary>Nonprinting validation. Sheet estimates are null when the destination did not report its duplex default.</summary>
public sealed class PrintPreflight {
    private PrintPreflight() { }
    /// <summary>Destination selected for this check.</summary>
    public string Destination { get; private init; } = "";
    /// <summary>Source of the validation evidence.</summary>
    public PrintValidation Validation { get; private init; }
    /// <summary>Whether the current settings policy permits submission.</summary>
    public bool CanSubmit { get; private init; }
    /// <summary>Selected document pages per copy.</summary>
    public int SelectedPages { get; private init; }
    /// <summary>Composed sides per copy, excluding blank backs.</summary>
    public int PrintedSides { get; private init; }
    /// <summary>Requested collated copies.</summary>
    public int Copies { get; private init; }
    /// <summary>Estimated sheets per copy.</summary>
    public int? PhysicalSheets { get; private init; }
    /// <summary>Estimated sheets across all copies.</summary>
    public long? TotalPhysicalSheets => Settings.Any(s => s.Attribute == "copies" && s.Ignored) ? null : (long?)PhysicalSheets * Copies;
    /// <summary>Unused back sides per copy under duplex.</summary>
    public int? BlankBacks { get; private init; }
    /// <summary>First sheet's imageable area, if known.</summary>
    public PrintArea? PrintableArea { get; private init; }
    /// <summary>Settings with known substitutions and unverified values.</summary>
    public IReadOnlyList<PrintSetting> Settings { get; private init; } = [];

    internal static PrintPreflight Create(PrintJob job, PrintDeliveryOptions options, string destination,
        PrintValidation validation, PrintDuplex duplex, IReadOnlyList<string> ignored, PrintArea? area = null) {
        int sides = job.Plan.Sheets.Count;
        bool? two = duplex == PrintDuplex.PrinterDefault ? null : duplex != PrintDuplex.SingleSided;
        var settings = new List<PrintSetting>();
        void Add(string name, string? value, string? effective = null) {
            if (value is null) return;
            bool dropped = ignored.Contains(name) || (ignored.Contains("media-col") && name is "media" or "media-source" or "media-type" or "borderless");
            settings.Add(new(name, value, effective ?? (dropped || validation == PrintValidation.Capabilities ? null : value), dropped));
        }
        if (duplex == PrintDuplex.PrinterDefault)
            settings.Add(new("sides", options.Duplex.ToString(), null, ignored.Contains("sides")));
        else Add("sides", options.Duplex.ToString(), duplex.ToString());
        Add("copies", options.Copies.ToString(System.Globalization.CultureInfo.InvariantCulture));
        Add("media", string.Join(", ", job.Plan.Sheets.Select(sheet => sheet.PaperSize.Width.ToPoints().ToString("G6", System.Globalization.CultureInfo.InvariantCulture)
            + " x " + sheet.PaperSize.Height.ToPoints().ToString("G6", System.Globalization.CultureInfo.InvariantCulture) + " pt").Distinct()));
        Add("media-source", options.PaperSourceId);
        Add("media-type", options.MediaTypeId);
        if (options.Borderless) Add("borderless", "true");
        if (options.Finishings.Count > 0) Add("finishings", string.Join(", ", options.Finishings));
        if (options.Quality != PrintQuality.PrinterDefault) Add("print-quality", options.Quality.ToString());
        foreach (string name in ignored.Distinct())
            if (!settings.Any(item => item.Attribute == name)) settings.Add(new(name, "requested", null, true));
        return new PrintPreflight {
            Destination = destination, Validation = validation, Settings = settings.AsReadOnly(), PrintableArea = area,
            CanSubmit = !options.RequireExactSettings || (validation != PrintValidation.Capabilities && ignored.Count == 0),
            SelectedPages = job.Plan.SelectedPages.Count, PrintedSides = sides, Copies = options.Copies,
            PhysicalSheets = two is null ? null : two.Value ? (sides + 1) / 2 : sides,
            BlankBacks = two is null ? null : two.Value ? sides % 2 : 0
        };
    }
}

/// <summary>Composed content and a snapshot of the requested delivery settings. Reuse the job for preview and submission.</summary>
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
    /// <summary>Use RenderSheet for previews of the composed pages.</summary>
    public PrintJob Job { get; }
    /// <summary>Conversion report for non-PDF input.</summary>
    public OfficeConversionReport? Conversion { get; }
    /// <summary>Checks current printer settings without sending the document.</summary>
    public async Task<PrintPreflight> PreflightAsync(CancellationToken cancellationToken = default) {
        var result = await _service.PreflightAsync(Job, _delivery, cancellationToken).ConfigureAwait(false);
        _checked = result;
        return result;
    }
    /// <summary>Submits the prepared content once per invocation.</summary>
    public async Task<PrintResult> SubmitAsync(CancellationToken cancellationToken = default) {
        if (_delivery.RequireExactSettings && _service is not PrintService)
            throw new NotSupportedException("The selected provider cannot verify exact settings.");
        var options = _delivery.Snapshot();
        if (_checked is { } check) {
            if (!check.CanSubmit) throw new NotSupportedException("The selected settings failed preflight.");
            // Keep the requested queue so a definitive direct refusal can still use its driver.
            if (check.Validation == PrintValidation.WindowsDriver) options.Route = PrintRoute.Queue;
        }
        PrintSubmission submission = await _service.SubmitAsync(Job, options, cancellationToken).ConfigureAwait(false);
        return new PrintResult(submission, Job.ContentKind, Job.Diagnostics, Conversion);
    }
}

public static partial class PrintServiceExtensions {
    /// <summary>Checks an already composed job. Custom providers expose advertised capabilities only.</summary>
    public static async Task<PrintPreflight> PreflightAsync(this IPrintService service, PrintJob job, PrintDeliveryOptions options,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(service);
        ArgumentNullException.ThrowIfNull(job);
        ArgumentNullException.ThrowIfNull(options);
        cancellationToken.ThrowIfCancellationRequested();
        PrintDeliveryOptions snapshot = options.Snapshot();
        if (service is PrintService native) return await native.CheckAsync(job, snapshot, cancellationToken).ConfigureAwait(false);
        var caps = await service.GetCapabilitiesAsync(snapshot.PrinterName, cancellationToken).ConfigureAwait(false);
        return CheckCapabilities(caps, job, snapshot);
    }

    internal static PrintPreflight CheckCapabilities(PrinterCapabilities caps, PrintJob job, PrintDeliveryOptions options) {
        bool dropped = caps.SupportsDuplex == false && options.Duplex is PrintDuplex.LongEdge or PrintDuplex.ShortEdge;
        return PrintPreflight.Create(job, options, options.PrinterName, PrintValidation.Capabilities,
            caps.SupportsDuplex == false ? PrintDuplex.SingleSided : PrintDuplex.PrinterDefault, dropped ? ["sides"] : []);
    }
}
