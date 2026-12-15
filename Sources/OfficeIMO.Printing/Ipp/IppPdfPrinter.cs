using System.Globalization;
using System.Net.Http;
using System.Text;
using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

/// <summary>An IPP printer and how to reach it: a printer URI, or a CUPS queue on the local scheduler.</summary>
internal sealed class IppPrinterEndpoint {
    private readonly Func<HttpMessageHandler>? _createHandler;
    private readonly string? _jobPrefix;
    private readonly IppSecurity _security;
    private readonly bool _localScheduler;

    private IppPrinterEndpoint(string printerName, Uri printerUri, Func<HttpMessageHandler>? createHandler, string? jobPrefix, IppSecurity security, bool localScheduler) {
        PrinterName = printerName;
        PrinterUri = printerUri;
        _createHandler = createHandler;
        _jobPrefix = jobPrefix;
        _security = security;
        _localScheduler = localScheduler;
    }

    /// <summary>The name callers use: the URI for a printer addressed by URI, or the queue name.</summary>
    public string PrinterName { get; }
    public Uri PrinterUri { get; }
    /// <summary>Limit for each request, or null for the client default; short when only asking whether a device answers.</summary>
    public TimeSpan? RequestTimeout { get; set; }

    public static IppPrinterEndpoint ForUri(string printerName, Uri printerUri, Func<HttpMessageHandler>? createHandler = null, IppSecurity? security = null) =>
        new(printerName, printerUri, createHandler, null, security ?? IppSecurity.None, false);

    /// <summary>A CUPS queue; job identifiers take the lp form <c>queue-number</c>. A scheduler on this host also answers CUPS's local authentication.</summary>
    public static IppPrinterEndpoint ForCupsQueue(string queue, Uri printerUri, Func<HttpMessageHandler>? createHandler, IppSecurity? security = null, bool localScheduler = false) =>
        new(queue, printerUri, createHandler, queue + "-", security ?? IppSecurity.None, localScheduler);

    /// <summary>The scheduler itself, for CUPS-Get-Printers and CUPS-Get-Default.</summary>
    public static IppPrinterEndpoint ForScheduler(Uri schedulerUri, Func<HttpMessageHandler>? createHandler, IppSecurity security, bool localScheduler) =>
        new("CUPS", schedulerUri, createHandler, null, security, localScheduler);

    /// <exception cref="PrinterException">Encryption is required and this connection has none.</exception>
    public IppPrintClient CreateClient() {
        if (_security.RequireEncryption && !_localScheduler && PrinterUri.Scheme != "ipps")
            throw new PrinterException(PrinterFailureReason.EncryptionRequired, $"{PrinterUri} is not an encrypted address. Use the printer's ipps:// URI.");
        // ipps:// connections always go through the check, so a refused certificate can be reported with its fingerprint.
        IppCertificateCheck? certificates = _createHandler is null && (PrinterUri.Scheme == "ipps" || _security.Fingerprints.Count > 0)
            ? new IppCertificateCheck(_security.Fingerprints) : null;
        HttpMessageHandler handler = _createHandler?.Invoke() ?? IppHttpTransport.CreateDefaultHandler(certificates);
        return new(PrinterUri, handler, true, new IppPrintClientOptions {
            RequestingUserName = RequestingUserName(),
            Timeout = RequestTimeout ?? TimeSpan.FromMinutes(5),
            Authenticator = _security.Authenticator(IppHttpTransport.ToHttpUri(PrinterUri), _localScheduler),
            Certificates = certificates
        });
    }

    public string FormatJobId(int id) => _jobPrefix + id.ToString(CultureInfo.InvariantCulture);

    public int ParseJobId(string jobId) {
        string number = _jobPrefix is not null && jobId.StartsWith(_jobPrefix, StringComparison.Ordinal) ? jobId.Substring(_jobPrefix.Length) : jobId;
        if (!int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out int id) || id < 1)
            throw new ArgumentException($"'{jobId}' is not a job identifier of {PrinterName}.", nameof(jobId));
        return id;
    }

    /// <summary>The operating-system user; CUPS lets job owners cancel their own jobs.</summary>
    private static string? RequestingUserName() {
        string name;
        try { name = Environment.UserName; } catch (PlatformNotSupportedException) { return null; }
        return name is { Length: > 0 and <= 255 } && !name.Any(char.IsControl) ? name : null;
    }
}

/// <summary>Delivers print jobs to IPP printers: vector PDF where accepted, PWG raster otherwise.</summary>
internal static class IppPdfPrinter {
    internal const string PdfFormat = "application/pdf", PwgRasterFormat = "image/pwg-raster", UrfFormat = "image/urf", PclmFormat = "application/PCLm";

    internal static async Task<PrinterCapabilities> GetCapabilitiesAsync(IppPrinterEndpoint endpoint, PrinterCapabilityCache cache, CancellationToken token) {
        using IppPrintClient client = endpoint.CreateClient();
        IppPrinterCapabilities printer = await client.GetCapabilitiesAsync(token).ConfigureAwait(false);
        cache.Set(endpoint.PrinterName, printer);
        return MapCapabilities(endpoint.PrinterName, printer);
    }

    internal static PrinterCapabilities MapCapabilities(string printerName, IppPrinterCapabilities printer) {
        var media = new List<PrinterMedia>();
        foreach (string keyword in printer.Media.Count > 0 ? printer.Media : printer.MediaSizes.Select(size => size.SizeName).OfType<string>()) {
            // custom_min_* and custom_max_* describe a custom-size range, not a selectable size.
            if (keyword.StartsWith("custom_", StringComparison.OrdinalIgnoreCase) || media.Any(item => item.Id == keyword)) continue;
            IppMedia? described = printer.MediaSizes.FirstOrDefault(size => size.SizeName == keyword);
            media.Add(new PrinterMedia(keyword, keyword, described is null ? PdfPrinterMediaNames.TryGetSize(keyword) : Size(described)));
        }
        string? defaultName = printer.MediaDefault ?? printer.MediaColDefault?.SizeName;
        PrinterMedia? defaultMedia = media.FirstOrDefault(item => item.Id == defaultName);
        if (defaultMedia is null && printer.MediaColDefault is { } colDefault)
            defaultMedia = new PrinterMedia(defaultName ?? "default", defaultName ?? "Printer default", Size(colDefault));
        return new PrinterCapabilities {
            PrinterName = printerName,
            Media = media,
            DefaultMedia = defaultMedia,
            PaperSources = printer.MediaSources.Where(source => source != "auto").Select(source => new PrinterPaperSource(source, source)).ToArray(),
            SupportsDuplex = printer.Sides.Count == 0 ? null : printer.Sides.Any(side => side.StartsWith("two-sided", StringComparison.Ordinal)),
            SupportsColor = printer.ColorModes.Count == 0 ? null : printer.ColorModes.Contains("color"),
            SupportsCollation = null,
            MaximumCopies = printer.MaxCopies,
            Resolutions = printer.Resolutions.Select(Dpi).Distinct().ToArray(),
            Finishings = printer.Finishings.Where(value => OfficeRuntimeCompatibility.IsDefined((PrintFinishing)value)).Select(value => (PrintFinishing)value).ToArray(),
            Qualities = printer.PrintQualities.Select(value => (PrintQuality)value).OrderBy(value => value).ToArray(),
            MediaTypes = printer.MediaTypes.Distinct(StringComparer.Ordinal).Select(type => new PrinterMediaType(type, type)).ToArray(),
            CustomMediaRanges = printer.MediaRanges.Select(range => new PrinterCustomMediaRange(
                SizeOf(range.MinimumWidth, range.MinimumHeight), SizeOf(range.MaximumWidth, range.MaximumHeight), range.IsRoll)).ToArray(),
            SupportsBorderless = Borderless(printer),
            DocumentFormats = printer.DocumentFormats.ToArray()
        };
    }

    /// <summary>Zero margins in media-col-database, or 0 among every media-*-margin-supported list; null when the printer reports neither.</summary>
    private static bool? Borderless(IppPrinterCapabilities printer) {
        if (printer.MediaSizes.Any(media => media is { LeftMargin: 0, RightMargin: 0, TopMargin: 0, BottomMargin: 0 })) return true;
        if (printer.MarginsSupported.Count == 4 && printer.MarginsSupported.All(side => side.Count > 0))
            return printer.MarginsSupported.All(side => side.Contains(0));
        return printer.MediaSizes.Any(media => media.LeftMargin is not null) ? false : null;
    }

    private static OfficePageSize SizeOf(int width, int height) => new(OfficeLength.Points(width / 2540D * 72D), OfficeLength.Points(height / 2540D * 72D));

    internal static async Task<PrintSubmission> SubmitAsync(IppPrinterEndpoint endpoint, PrintJob job, PrintDeliveryOptions options,
        PrinterCapabilityCache cache, CancellationToken token, bool refuseIgnored = false) {
        using IppPrintClient client = endpoint.CreateClient();
        if (!cache.TryGet(endpoint.PrinterName, out IppPrinterCapabilities printer)) {
            printer = await client.GetCapabilitiesAsync(token).ConfigureAwait(false);
            cache.Set(endpoint.PrinterName, printer);
        }
        return await SubmitAsync(endpoint, client, printer, job, options, token, refuseIgnored).ConfigureAwait(false);
    }

    internal static void RefuseOutputFile(PrintDeliveryOptions options) {
        if (options.OutputFilePath is not null) throw new ArgumentException("Only Windows file printers write an output file.", nameof(options));
    }

    // refuseIgnored: Refuses a job with settings the printer does not report, because another route may honor them.
    internal static async Task<PrintSubmission> SubmitAsync(IppPrinterEndpoint endpoint, IppPrintClient client, IppPrinterCapabilities printer,
        PrintJob job, PrintDeliveryOptions options, CancellationToken token, bool refuseIgnored = false) {
        RefuseOutputFile(options);
        IppDeliveryPlan plan = Plan(job.Plan, job.ContentKind, job.MaxPixelsPerImage, options, printer, endpoint.PrinterName);
        if (options.RequireExactSettings) {
            plan.Ignored.ThrowIfExactRequired();
            try {
                plan.Ignored.AddAttributes(await client.ValidateJobAsync(plan.DocumentFormat, plan.JobOptions, token).ConfigureAwait(false));
            } catch (IppException error) when (error.StatusCode == StatusOperationNotSupported || error.Reason == PrinterFailureReason.UnsupportedSettings) {
                plan.Ignored.AddAttributes(error.UnsupportedAttributes);
                throw PrinterException.Unsupported(plan.Ignored.ToList(), error);
            }
            plan.Ignored.ThrowIfExactRequired();
        } else if (refuseIgnored && plan.Ignored.Count > 0) {
            throw PrinterException.Unsupported(plan.Ignored.ToList());
        }
        // PDF documents are rewound and PWG raster is encoded again if a busy printer asks for the job to be sent later.
        Func<Stream> openDocument;
        if (plan.Kind == IppDocumentKind.VectorPdf || plan.Kind == IppDocumentKind.RasterPdf && job.ContentKind == PrintContentKind.Raster && job.Plan.ColorMode != PrintColorMode.Grayscale) {
            openDocument = job.OpenContent;
        } else if (plan.Kind == IppDocumentKind.RasterPdf) {
            byte[] rasterPdf;
            try {
                rasterPdf = job.RasterizeToPdf(options.MaximumRasterDpi, token);
            } catch (InvalidOperationException error) {
                throw new PrinterException(PrinterFailureReason.UnsupportedDocument, "The raster PDF could not be prepared for this printer.", error);
            }
            openDocument = () => new MemoryStream(rasterPdf, writable: false);
        } else {
            openDocument = () => new RasterJobStream(job, plan, token);
        }
        IppSubmission submission;
        try {
            submission = await client.PrintAsync(openDocument, plan.DocumentFormat, plan.JobOptions, token).ConfigureAwait(false);
        } catch (IppException error) when (error.Reason == PrinterFailureReason.UnsupportedSettings) {
            plan.Ignored.AddAttributes(error.UnsupportedAttributes);
            throw PrinterException.Unsupported(plan.Ignored.ToList(), error);
        }
        plan.Ignored.AddAttributes(submission.UnsupportedAttributes);
        return new PrintSubmission(endpoint.PrinterName, endpoint.FormatJobId(submission.Job.Id), job.Plan.Sheets.Count, options.Copies, null) {
            IgnoredSettings = plan.Ignored.ToList(),
            DeliveryFormat = plan.Kind == IppDocumentKind.VectorPdf ? PrintDeliveryFormat.Pdf : PrintDeliveryFormat.Raster
        };
    }

    internal static async Task<PrinterStatus> GetPrinterStatusAsync(IppPrinterEndpoint endpoint, CancellationToken token) {
        using IppPrintClient client = endpoint.CreateClient();
        return MapPrinterStatus(endpoint.PrinterName, await client.GetStatusAsync(token).ConfigureAwait(false));
    }

    internal static PrinterStatus MapPrinterStatus(string printerName, IppPrinterCapabilities printer) =>
        new(printerName, printer.State switch {
            IppPrinterState.Processing => PrinterState.Processing, IppPrinterState.Stopped => PrinterState.Stopped, IppPrinterState.Idle => PrinterState.Idle, _ => PrinterState.Unknown
        }) { StateReasons = printer.StateReasons, StateMessage = printer.StateMessage, IsAcceptingJobs = printer.IsAcceptingJobs };

    internal static async Task<PrintJobStatus> GetJobAsync(IppPrinterEndpoint endpoint, string jobId, CancellationToken token) {
        int id = endpoint.ParseJobId(jobId);
        using IppPrintClient client = endpoint.CreateClient();
        return await ReadJobAsync(endpoint, client, id, jobId, token).ConfigureAwait(false);
    }

    /// <summary>Sends Cancel-Job, then reports the job. A job that already finished or is unknown is reported, not treated as an error.</summary>
    internal static async Task<PrintJobStatus> CancelJobAsync(IppPrinterEndpoint endpoint, string jobId, CancellationToken token) {
        int id = endpoint.ParseJobId(jobId);
        using IppPrintClient client = endpoint.CreateClient();
        try {
            await client.CancelJobAsync(id, token).ConfigureAwait(false);
        } catch (IppException error) when (error.StatusCode is StatusNotPossible or StatusGone or StatusNotFound) {
            PrintJobStatus current = await ReadJobAsync(endpoint, client, id, jobId, token).ConfigureAwait(false);
            if (!current.IsTerminal) throw;
            return current;
        }
        return await ReadJobAsync(endpoint, client, id, jobId, token).ConfigureAwait(false);
    }

    internal const int StatusOperationNotSupported = 0x0501;
    private const int StatusNotPossible = 0x0404, StatusNotFound = 0x0406, StatusGone = 0x0407;

    private static async Task<PrintJobStatus> ReadJobAsync(IppPrinterEndpoint endpoint, IppPrintClient client, int id, string jobId, CancellationToken token) {
        IppJobInfo job;
        try {
            job = await client.GetJobAsync(id, token).ConfigureAwait(false);
        } catch (IppException error) when (error.StatusCode is StatusNotFound or StatusGone) {
            return new PrintJobStatus(endpoint.PrinterName, jobId, PrintJobState.Removed);
        }
        return MapJob(endpoint.PrinterName, jobId, job);
    }

    internal static PrintJobStatus MapJob(string printerName, string jobId, IppJobInfo job) =>
        new(printerName, jobId, job.State switch {
            IppJobState.Pending => PrintJobState.Pending,
            IppJobState.Held => PrintJobState.Held,
            IppJobState.Processing => PrintJobState.Processing,
            IppJobState.Stopped => PrintJobState.Stopped,
            IppJobState.Canceled => PrintJobState.Canceled,
            IppJobState.Aborted => PrintJobState.Aborted,
            IppJobState.Completed => PrintJobState.Completed,
            _ => PrintJobState.Unknown
        }) { StateReasons = job.StateReasons, StateMessage = job.StateMessage };

    /// <summary>Chooses the document format and job attributes for a printer, leaving out options the printer does not report.</summary>
    internal static IppDeliveryPlan Plan(PrintPlan sheets, PrintContentKind contentKind, long maximumPixels, PrintDeliveryOptions options,
        IppPrinterCapabilities printer, string printerName) {
        bool grayscale = sheets.ColorMode == PrintColorMode.Grayscale;
        bool acceptsPdf = Accepts(printer, PdfFormat);
        RasterFormat[] rasterFormats = RasterFormats(printer).ToArray();
        double largest = sheets.Sheets.Max(sheet => sheet.PaperSize.Width.ToPoints() / 72D * (sheet.PaperSize.Height.ToPoints() / 72D));
        double budget = Math.Floor(Math.Sqrt(maximumPixels / largest));
        // The preferred raster format that keeps the job's colors and renders within the pixel budget and the caller's resolution limit.
        // A printer that also takes PDF gets raster PDF rather than a format that would drop color or exceed either; one that does not gets
        // a compatible raster format or a failure before submission.
        bool Fits(int device, int scale) {
            double dpi = (double)device / scale;
            return sheets.Sheets.All(sheet => {
                double width = Math.Ceiling(sheet.PaperSize.Width.ToPoints() * dpi / 72) * scale;
                double height = Math.Ceiling(sheet.PaperSize.Height.ToPoints() * dpi / 72) * scale;
                return width <= RasterPage.MaxDimension && height <= RasterPage.MaxDimension && width * height <= maximumPixels;
            });
        }
        bool Renders(RasterFormat format) => RenderResolution(format.Resolutions, budget, options.MaximumRasterDpi, Fits) is not null;
        RasterFormat? raster = rasterFormats.FirstOrDefault(format => (grayscale || format.Rgb) && Renders(format))
            ?? (acceptsPdf ? null : rasterFormats.FirstOrDefault(Renders) ?? rasterFormats.FirstOrDefault());

        int maximumCopies = Math.Max(1, printer.MaxCopies);
        // A printer that converts PDF to monochrome itself, and can make the requested copies, is sent the vector PDF;
        // otherwise grayscale sheets are rasterized as the preview shows them, with copies repeated in the document when needed.
        bool printerConvertsGray = !options.RasterizeGrayscale && printer.ColorModes.Contains("monochrome") && options.Copies <= maximumCopies;
        // Copies beyond the printer's own limit are repeated in a raster document when the printer accepts one.
        bool repeatsCopies = options.Copies > maximumCopies && raster is not null;
        var plan = new IppDeliveryPlan(options, sheets);
        if (contentKind == PrintContentKind.Vector && acceptsPdf && !repeatsCopies && (!grayscale || printerConvertsGray)) plan.Kind = IppDocumentKind.VectorPdf;
        else if (raster is not null) plan.Kind = raster.Kind;
        else if (acceptsPdf) plan.Kind = IppDocumentKind.RasterPdf;
        else throw new PrinterException(PrinterFailureReason.UnsupportedDocument, "The printer accepts none of application/pdf, PWG raster (sgray_8 or srgb_8), Apple raster (W8 or SRGB24) or PCLm. It lists: "
            + string.Join(", ", printer.DocumentFormats) + ".");
        plan.DocumentFormat = plan.Kind switch {
            IppDocumentKind.PwgRaster => PwgRasterFormat, IppDocumentKind.UrfRaster => UrfFormat, IppDocumentKind.Pclm => PclmFormat, _ => PdfFormat
        };

        PrinterCapabilities mapped = MapCapabilities(printerName, printer);
        var job = new IppJobOptions { Copies = 1, JobName = JobName(options.JobName), AttributeFidelity = options.RequireExactSettings };
        plan.JobOptions = job;

        if (options.Copies > 1) {
            // Raster pages are not stored by every printer, so multi-sheet raster copies are sent as collated sheet sequences.
            bool printerCopies = options.Copies <= maximumCopies && (!plan.IsRaster || sheets.Sheets.Count == 1);
            if (printerCopies) job.Copies = options.Copies;
            else if (plan.IsRaster) plan.SoftwareCopies = options.Copies;
            else {
                job.Copies = maximumCopies;
                plan.Ignored.Add(PrintSettingKind.Copies, effective: maximumCopies.ToString(CultureInfo.InvariantCulture));
            }
        }

        if (options.Duplex != PrintDuplex.PrinterDefault) {
            string sides = options.Duplex switch {
                PrintDuplex.SingleSided => "one-sided", PrintDuplex.LongEdge => "two-sided-long-edge", _ => "two-sided-short-edge"
            };
            if (printer.Sides.Count > 0 && !printer.Sides.Contains(sides)) plan.Ignored.Add(PrintSettingKind.Duplex);
            else job.Sides = sides;
        }
        // A job without sides prints with the printer's sides-default, which decides where software copies and back sides fall.
        string? effectiveSides = job.Sides ?? printer.SidesDefault;
        plan.Duplex = effectiveSides is not null && effectiveSides.StartsWith("two-sided", StringComparison.Ordinal);
        plan.Tumble = effectiveSides == "two-sided-short-edge";

        if (options.Finishings.Count > 0) {
            // Copies repeated in the raster stream reach the printer as one set, which it would staple, punch or fold as a single stack.
            PrintFinishing[] finishings = plan.SoftwareCopies > 1 ? [] : options.Finishings.Where(mapped.Finishings.Contains).ToArray();
            foreach (PrintFinishing finishing in options.Finishings.Except(finishings)) plan.Ignored.Add(finishing);
            if (finishings.Length > 0) job.Finishings = finishings.Select(finishing => (int)finishing).ToArray();
        }
        if (options.Quality != PrintQuality.PrinterDefault) {
            if (mapped.Qualities.Contains(options.Quality)) job.PrintQuality = plan.PrintQuality = (int)options.Quality;
            else plan.Ignored.Add(PrintSettingKind.Quality);
        }

        OfficePageSize first = sheets.Sheets[0].PaperSize;
        bool uniform = sheets.Sheets.All(sheet => PdfPrinterMediaNames.SameSize(sheet.PaperSize, first));
        PrinterMedia?[] matches = sheets.Sheets.Select(sheet => PdfPrinterMediaNames.Match(mapped.Media, mapped.DefaultMedia, sheet.PaperSize)).ToArray();
        plan.MediaNames = matches.Select(match => match?.Id).ToArray();
        if (mapped.CustomMediaRanges.Count > 0) {
            // A size the printer neither lists nor accepts as a custom or roll size would be substituted or refused by the printer.
            for (int index = 0; index < matches.Length; index++) {
                OfficePageSize paper = sheets.Sheets[index].PaperSize;
                if (matches[index] is null && !mapped.CustomMediaRanges.Any(range => range.Contains(paper)))
                    plan.Ignored.Add(PrintSettingKind.Paper, IgnoredPrintSettings.Describe(paper));
            }
        }
        // One media collection describes the whole job, so a source, type or borderless request cannot accompany several paper sizes.
        bool paperRequested = !plan.Ignored.Contains(PrintSettingKind.Paper);
        string? source = uniform && options.PaperSourceId is not null && printer.MediaSources.Contains(options.PaperSourceId) ? options.PaperSourceId : null;
        string? type = uniform && options.MediaTypeId is not null && printer.MediaTypes.Contains(options.MediaTypeId) ? options.MediaTypeId : null;
        bool borderless = uniform && options.Borderless && mapped.SupportsBorderless == true;
        if (options.PaperSourceId is not null && source is null) plan.Ignored.Add(PrintSettingKind.PaperSource);
        if (options.MediaTypeId is not null && type is null) plan.Ignored.Add(PrintSettingKind.MediaType);
        if (options.Borderless && !borderless) plan.Ignored.Add(PrintSettingKind.Borderless);
        if (source is not null || type is not null || borderless) {
            job.MediaCol = (paperRequested ? MediaCol(first, matches[0], mapped.CustomMediaRanges) : new IppMedia(0, 0)) with { Source = source, Type = type };
            if (borderless) job.MediaCol = job.MediaCol with { LeftMargin = 0, RightMargin = 0, TopMargin = 0, BottomMargin = 0 };
            plan.MediaType = type;
        } else if (uniform && paperRequested) {
            // A size the printer does not list can be requested by dimensions only from printers that describe media as collections.
            bool acceptsMediaCol = printer.MediaSizes.Count > 0 || printer.MediaColDefault is not null || printer.MediaSources.Count > 0;
            if (plan.MediaNames[0] is { } keyword) job.Media = keyword;
            else if (acceptsMediaCol) job.MediaCol = MediaCol(first, null, mapped.CustomMediaRanges);
            else plan.Ignored.Add(PrintSettingKind.Paper);
        }

        if (plan.IsRaster) {
            RasterFormat format = raster!;
            (plan.RasterDpi, plan.RasterScale) = RenderResolution(format.Resolutions, budget, options.MaximumRasterDpi, Fits)
                ?? throw new PrinterException(PrinterFailureReason.UnsupportedDocument, "The printer's raster resolutions cannot be rendered within the job's pixel budget and resolution limit.");
            plan.ColorSpace = (grayscale && format.Gray) || !format.Rgb ? RasterColorSpace.Gray8 : RasterColorSpace.Rgb8;
            plan.SheetBack = format.SheetBack;
            plan.StripHeight = format.StripHeight;
            // A sheet cut from a roll wider than its length is fed long edge first, so its pixels are laid out landscape.
            plan.LandscapeFeed = job.MediaCol is { } media && media.Width > media.Height;
        } else {
            // Sheets are composed at their paper size and orientation; the printer must not scale or rotate them again.
            if (printer.PrintScaling.Contains("none")) job.PrintScaling = "none";
        }
        string colorMode = grayscale ? "monochrome" : "color";
        if (printer.ColorModes.Contains(colorMode)) job.ColorMode = colorMode;
        return plan;
    }

    /// <summary>
    /// The device resolution and the factor each rendered pixel is repeated by, or null when the printer's resolutions cannot be rendered:
    /// the largest resolution within the caller's limit and the pixel budget, otherwise the lowest one rendered at the largest whole fraction
    /// within the limit. A printer that lists only resolutions above the caller's limit, such as many lasers and CUPS queues at 600 dpi only,
    /// gets sheets rendered at that fraction with each pixel repeated, because four times the pixels would cost four times the time without
    /// the detail the caller asked for. Sheets render at 36 to 600 dpi. The device pixel budget applies before scaling.
    /// </summary>
    private static (int Dpi, int Scale)? RenderResolution(int[] resolutions, double budget, double maximumDpi, Func<int, int, bool> fits) {
        foreach (int dpi in Enumerable.Reverse(resolutions))
            if (dpi <= maximumDpi && dpi <= budget && fits(dpi, 1)) return (dpi, 1);
        foreach (int device in resolutions) {
            if (device > budget) continue;
            for (int scale = 2; scale <= device / 36; scale++)
                if (device % scale == 0 && device / scale <= maximumDpi && fits(device, scale)) return (device, scale);
        }
        return null;
    }


    /// <summary>A raster format the printer accepts, with what it reports for that format.</summary>
    internal sealed record RasterFormat(IppDocumentKind Kind, int[] Resolutions, bool Gray, bool Rgb, string? SheetBack, int StripHeight);

    /// <summary>Raster formats in order of preference: PWG raster (IPP Everywhere), Apple raster, then PCLm.</summary>
    internal static IEnumerable<RasterFormat> RasterFormats(IppPrinterCapabilities printer) {
        if (Accepts(printer, PwgRasterFormat)) {
            int[] resolutions = SquareDpi(printer.PwgRasterResolutions);
            bool rgb = printer.PwgRasterTypes.Contains("srgb_8"), gray = printer.PwgRasterTypes.Contains("sgray_8");
            if (resolutions.Length > 0 && (rgb || gray)) yield return new(IppDocumentKind.PwgRaster, resolutions, gray, rgb, printer.PwgRasterSheetBack, 0);
        }
        if (Accepts(printer, UrfFormat)) {
            var resolutions = new List<int>();
            string? sheetBack = null;
            foreach (string keyword in printer.UrfSupported) {
                if (keyword.StartsWith("RS", StringComparison.Ordinal)) {
                    foreach (string value in keyword.Substring(2).Split('-'))
                        if (int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int dpi) && dpi is >= 36 and <= 9600) resolutions.Add(dpi);
                } else if (keyword.StartsWith("DM", StringComparison.Ordinal)) {
                    // Apple raster duplex modes: DM1 normal, DM2 flipped, DM3 rotated and DM4 manual-tumble back sides.
                    sheetBack = keyword switch { "DM1" => "normal", "DM2" => "flipped", "DM3" => "rotated", "DM4" => "manual-tumble", _ => sheetBack };
                }
            }
            bool rgb = printer.UrfSupported.Contains("SRGB24"), gray = printer.UrfSupported.Contains("W8");
            int[] distinct = resolutions.Distinct().OrderBy(dpi => dpi).ToArray();
            if (distinct.Length > 0 && (rgb || gray)) yield return new(IppDocumentKind.UrfRaster, distinct, gray, rgb, sheetBack, 0);
        }
        if (Accepts(printer, PclmFormat)) {
            int[] resolutions = SquareDpi(printer.PclmResolutions);
            if (resolutions.Length > 0) {
                bool color = printer.ColorModes.Count == 0 || printer.ColorModes.Contains("color");
                yield return new(IppDocumentKind.Pclm, resolutions, true, color, printer.PclmBackSide, printer.PclmStripHeight is int strip and <= 4096 ? strip : 16);
            }
        }
    }

    private static int[] SquareDpi(IReadOnlyList<IppResolution> resolutions) =>
        resolutions.Select(Dpi).Where(dpi => dpi.HorizontalDpi == dpi.VerticalDpi && dpi.HorizontalDpi is >= 36 and <= 9600)
            .Select(dpi => dpi.HorizontalDpi).Distinct().OrderBy(dpi => dpi).ToArray();

    private static bool Accepts(IppPrinterCapabilities printer, string format) => printer.DocumentFormats.Contains(format, StringComparer.OrdinalIgnoreCase);

    /// <summary>A media-col for the paper, using the printer's own dimensions for a matched size so they compare equal to its media database.</summary>
    private static IppMedia MediaCol(OfficePageSize paper, PrinterMedia? match, IReadOnlyList<PrinterCustomMediaRange> ranges) {
        if (match?.Size is { } size) paper = size;
        string? sizeName = match?.Id;
        double shortSide = Math.Min(paper.Width.ToPoints(), paper.Height.ToPoints()), longSide = Math.Max(paper.Width.ToPoints(), paper.Height.ToPoints());
        // Sizes are described short side across the feed, unless only the other orientation fits a range, such as a short cut from a wide roll.
        if (match is null && ranges.Count > 0 && !ranges.Any(range => range.Fits(shortSide, longSide)) && ranges.Any(range => range.Fits(longSide, shortSide)))
            return new IppMedia(Hundredths(longSide), Hundredths(shortSide));
        return new IppMedia(Hundredths(shortSide), Hundredths(longSide)) { SizeName = sizeName };
    }

    private static int Hundredths(double points) => (int)Math.Round(points / 72D * 2540D, MidpointRounding.AwayFromZero);

    private static OfficePageSize Size(IppMedia media) => PdfPrinterMediaNames.Portrait(media.Width / 2540D * 72D, media.Height / 2540D * 72D);

    private static PrinterDpi Dpi(IppResolution resolution) => resolution.Units == IppResolutionUnits.DotsPerInch
        ? new(resolution.CrossFeed, resolution.Feed)
        : new((int)Math.Round(resolution.CrossFeed * 2.54), (int)Math.Round(resolution.Feed * 2.54));

    private static string JobName(string documentName) {
        string name = new(documentName.Select(character => char.IsControl(character) ? ' ' : character).ToArray());
        name = name.Trim();
        if (name.Length == 0) name = PrintDeliveryOptions.FallbackDocumentName;
        // IPP names hold at most 255 bytes, and a character outside the basic plane is not split.
        int length = 0, bytes = 0;
        while (length < name.Length) {
            bool pair = char.IsSurrogatePair(name, length);
            // An unpaired surrogate is sent as U+FFFD, which takes three bytes as well.
            bytes += pair ? 4 : name[length] < 0x80 ? 1 : name[length] < 0x800 ? 2 : 3;
            if (bytes > 255) return name.Substring(0, length);
            length += pair ? 2 : 1;
        }
        return name;
    }
}

internal enum IppDocumentKind {
    /// <summary>The job's vector PDF content.</summary>
    VectorPdf,
    /// <summary>A PDF of raster sheets, for printers that accept PDF but no raster format.</summary>
    RasterPdf,
    /// <summary>PWG raster rendered from the job's sheets.</summary>
    PwgRaster,
    /// <summary>Apple raster (image/urf) rendered from the job's sheets.</summary>
    UrfRaster,
    /// <summary>PCLm (application/PCLm) rendered from the job's sheets.</summary>
    Pclm
}

/// <summary>Document format and job attributes chosen for one submission.</summary>
internal sealed class IppDeliveryPlan {
    internal IppDeliveryPlan(PrintDeliveryOptions options, PrintPlan sheets) => Ignored = new IgnoredPrintSettings(options, sheets);

    public IppDocumentKind Kind { get; set; }
    /// <summary>True for the formats rendered sheet by sheet: PWG raster, Apple raster and PCLm.</summary>
    public bool IsRaster => Kind is IppDocumentKind.PwgRaster or IppDocumentKind.UrfRaster or IppDocumentKind.Pclm;
    public string DocumentFormat { get; set; } = IppPdfPrinter.PdfFormat;
    public IppJobOptions JobOptions { get; set; } = new();
    /// <summary>Requested settings left out because the printer does not support them.</summary>
    public IgnoredPrintSettings Ignored { get; }
    /// <summary>Times the sheet sequence is repeated in the document when the printer does not make the copies.</summary>
    public int SoftwareCopies { get; set; } = 1;
    public bool Duplex { get; set; }
    public bool Tumble { get; set; }
    /// <summary>PWG media name for each sheet, or null where the printer lists no matching size.</summary>
    public IReadOnlyList<string?> MediaNames { get; set; } = [];
    /// <summary>Device resolution written to the PWG raster headers.</summary>
    public int RasterDpi { get; set; }
    /// <summary>Device pixels per rendered pixel along each edge; sheets render at <see cref="RasterDpi"/> divided by this.</summary>
    public int RasterScale { get; set; } = 1;
    public RasterColorSpace ColorSpace { get; set; }
    /// <summary>How back sides must be oriented: pwg-raster-document-sheet-back, the urf-supported DM mode or pclm-raster-back-side.</summary>
    public string? SheetBack { get; set; }
    /// <summary>True when the requested media is fed long edge first, so sheets are sent landscape rather than turned to portrait.</summary>
    public bool LandscapeFeed { get; set; }
    /// <summary>Rows per PCLm image strip.</summary>
    public int StripHeight { get; set; } = 16;
    /// <summary>media-type keyword written to raster page headers.</summary>
    public string? MediaType { get; set; }
    /// <summary>print-quality enum written to raster page headers, or 0.</summary>
    public int PrintQuality { get; set; }
}
