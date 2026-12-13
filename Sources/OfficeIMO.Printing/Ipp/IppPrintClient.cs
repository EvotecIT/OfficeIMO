using System.Net.Http;

namespace OfficeIMO.Printing;

/// <summary>
/// Prints to an IPP printer by URI (ipp:// or ipps://) without an installed queue, driver or CUPS tools.
/// </summary>
/// <remarks>
/// The client speaks IPP/2.0 and falls back to IPP/1.1 when the printer reports that 2.0 is unsupported.
/// It does not follow HTTP redirects. It answers HTTP authentication challenges through <see cref="IppPrintClientOptions.Authenticator"/>,
/// sending the request again when its document can be sent again. A request the printer refuses as busy is sent again after a short wait,
/// a few times, when its document can be sent again. Instances are safe for concurrent use.
/// </remarks>
internal sealed class IppPrintClient : IDisposable {
    private const int StatusVersionNotSupported = 0x0503, StatusBusy = 0x0507;
    // server-error-busy refuses the request without processing it (RFC 8011 section 13.1.5.8), so it is sent again after these waits.
    private static readonly TimeSpan[] DefaultBusyRetryDelays = { TimeSpan.FromMilliseconds(500), TimeSpan.FromSeconds(1), TimeSpan.FromSeconds(2) };
    private static readonly string[] JobAttributes = {
        "job-id", "job-uri", "job-state", "job-state-reasons", "job-state-message", "job-name"
    };

    private readonly IppHttpTransport _transport;
    private readonly IppPrintClientOptions _options;
    private readonly string _printerUri;
    private int _requestId;
    private volatile bool _useIpp11;

    /// <summary>Creates a client with its own HTTP connection handler.</summary>
    /// <param name="printerUri">Printer URI, such as ipp://printer.local/ipp/print. Port 631 is used when none is given.</param>
    /// <param name="options">Connection settings, or the defaults.</param>
    public IppPrintClient(Uri printerUri, IppPrintClientOptions? options = null)
        : this(printerUri, IppHttpTransport.CreateDefaultHandler(), true, options) {
    }

    /// <summary>Creates a client over a caller-supplied HTTP handler, for example to trust a printer's self-signed certificate.</summary>
    /// <param name="printerUri">Printer URI, such as ipps://printer.local/ipp/print.</param>
    /// <param name="handler">HTTP handler; it is not disposed with the client. Redirect responses are refused even if the handler would follow them.</param>
    /// <param name="options">Connection settings, or the defaults.</param>
    public IppPrintClient(Uri printerUri, HttpMessageHandler handler, IppPrintClientOptions? options = null)
        : this(printerUri, handler ?? throw new ArgumentNullException(nameof(handler)), false, options) {
    }

    internal IppPrintClient(Uri printerUri, HttpMessageHandler handler, bool disposeHandler, IppPrintClientOptions? options) {
        ArgumentNullException.ThrowIfNull(printerUri);
        if (!printerUri.IsAbsoluteUri || (printerUri.Scheme != "ipp" && printerUri.Scheme != "ipps"))
            throw new ArgumentException("The printer URI must be an absolute ipp:// or ipps:// URI.", nameof(printerUri));
        if (string.IsNullOrEmpty(printerUri.Host) || !string.IsNullOrEmpty(printerUri.UserInfo) || !string.IsNullOrEmpty(printerUri.Fragment))
            throw new ArgumentException("The printer URI needs a host and cannot contain credentials or a fragment.", nameof(printerUri));
        _options = (options ?? new IppPrintClientOptions()).Snapshot();
        PrinterUri = printerUri;
        _printerUri = printerUri.AbsoluteUri;
        if (_printerUri.Length > 1023) throw new ArgumentException("The printer URI is too long.", nameof(printerUri));
        _transport = new IppHttpTransport(printerUri, handler, disposeHandler, _options.Certificates);
    }

    /// <summary>The printer URI sent in each request.</summary>
    public Uri PrinterUri { get; }

    /// <summary>Waits before each new attempt of a request the printer refused as busy; the request fails once they are used up.</summary>
    internal IReadOnlyList<TimeSpan> BusyRetryDelays { get; set; } = DefaultBusyRetryDelays;

    /// <summary>Reads the printer's supported formats, media, finishing options and current state (Get-Printer-Attributes).</summary>
    public Task<IppPrinterCapabilities> GetCapabilitiesAsync(CancellationToken cancellationToken = default) =>
        GetPrinterAttributesAsync(cancellationToken, "all", "media-col-database");

    /// <summary>Reads only the printer's state, reasons, message and whether it accepts jobs (Get-Printer-Attributes).</summary>
    public Task<IppPrinterCapabilities> GetStatusAsync(CancellationToken cancellationToken = default) =>
        GetPrinterAttributesAsync(cancellationToken, "printer-state", "printer-state-reasons", "printer-state-message", "printer-is-accepting-jobs");

    private async Task<IppPrinterCapabilities> GetPrinterAttributesAsync(CancellationToken cancellationToken, params string[] attributes) {
        IppMessage request = NewRequest(IppOperation.GetPrinterAttributes);
        request.Groups[0].Add("requested-attributes", Keywords(attributes));
        IppMessage response = await SendAsync(request, null, null, cancellationToken).ConfigureAwait(false);
        IppAttributeGroup printer = response.FirstGroup(IppGroupTag.Printer)
            ?? throw IppCodec.Malformed("the response has no printer attributes.");
        return IppAttributeMapper.Capabilities(printer);
    }

    /// <summary>Checks job attributes without printing (Validate-Job).</summary>
    /// <returns>Attributes the printer would ignore or substitute.</returns>
    /// <exception cref="IppException">The printer rejected the attributes or format.</exception>
    public async Task<IReadOnlyList<string>> ValidateJobAsync(string documentFormat, IppJobOptions? options = null, CancellationToken cancellationToken = default) {
        IppMessage request = JobRequest(IppOperation.ValidateJob, documentFormat, options);
        IppMessage response = await SendAsync(request, null, null, cancellationToken).ConfigureAwait(false);
        return IppAttributeMapper.UnsupportedNames(response);
    }

    /// <summary>Submits a document (Print-Job). Document bytes are streamed from the array.</summary>
    /// <inheritdoc cref="PrintAsync(Stream, string, IppJobOptions?, CancellationToken)"/>
    public Task<IppSubmission> PrintAsync(byte[] document, string documentFormat, IppJobOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        return PrintAsync(new MemoryStream(document, writable: false), documentFormat, options, cancellationToken);
    }

    /// <summary>Submits a document (Print-Job), streaming it from its current position.</summary>
    /// <param name="document">Document data. Seekable streams are sent with a length and sent again when the printer is busy; others use chunked transfer
    /// and are sent once. The stream is not disposed.</param>
    /// <param name="documentFormat">MIME type the printer lists in document-format-supported, such as application/pdf or image/pwg-raster.</param>
    /// <param name="options">Job attributes, or the printer defaults.</param>
    /// <param name="cancellationToken">Cancels the submission.</param>
    /// <returns>The accepted job. Acceptance is not completion.</returns>
    /// <exception cref="IppException">The printer was unreachable or rejected the job before accepting any of it.</exception>
    /// <exception cref="PrinterException">The connection failed, timed out or was canceled after the document started streaming, or the acknowledgement was unusable; the job may print. Check the printer's jobs before retrying.</exception>
    public Task<IppSubmission> PrintAsync(Stream document, string documentFormat, IppJobOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        if (!document.CanRead) throw new ArgumentException("The document stream must be readable.", nameof(document));
        return PrintAsync(new RequestDocument(document, null), documentFormat, options, cancellationToken);
    }

    /// <summary>Submits a document (Print-Job) that <paramref name="openDocument"/> can produce again, so a forward-only stream can still be resent when the printer is busy.</summary>
    /// <param name="openDocument">Opens the document; the client disposes each stream it opens.</param>
    /// <param name="documentFormat">MIME type the printer lists in document-format-supported.</param>
    /// <param name="options">Job attributes, or the printer defaults.</param>
    /// <param name="cancellationToken">Cancels the submission.</param>
    /// <inheritdoc cref="PrintAsync(Stream, string, IppJobOptions?, CancellationToken)"/>
    internal async Task<IppSubmission> PrintAsync(Func<Stream> openDocument, string documentFormat, IppJobOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(openDocument);
        using var document = new RequestDocument(openDocument(), openDocument);
        return await PrintAsync(document, documentFormat, options, cancellationToken).ConfigureAwait(false);
    }

    private async Task<IppSubmission> PrintAsync(RequestDocument document, string documentFormat, IppJobOptions? options, CancellationToken cancellationToken) {
        IppMessage request = JobRequest(IppOperation.PrintJob, documentFormat, options);
        var started = new DeliveryState();
        IppMessage response;
        try {
            response = await SendAsync(request, document, started, cancellationToken).ConfigureAwait(false);
        } catch (Exception error) when (started.BodyStarted && error is not IppException { IsDefinitiveRejection: true }) {
            throw PrinterException.Uncertain(null, error);
        }
        IppAttributeGroup? job = response.FirstGroup(IppGroupTag.Job);
        if (job?["job-id"]?.First is not { Tag: IppValueTag.Integer } id) {
            throw PrinterException.Uncertain(null, IppCodec.Malformed("the printer accepted the job without returning a job-id."));
        }
        return new IppSubmission(IppAttributeMapper.Job(job, id.Integer), IppAttributeMapper.UnsupportedNames(response));
    }

    /// <summary>Reads a job's state (Get-Job-Attributes).</summary>
    /// <exception cref="IppException">The printer does not know the job (status 0x0406) or the request failed.</exception>
    public async Task<IppJobInfo> GetJobAsync(int jobId, CancellationToken cancellationToken = default) {
        if (jobId < 1) throw new ArgumentOutOfRangeException(nameof(jobId));
        IppMessage request = NewRequest(IppOperation.GetJobAttributes);
        request.Groups[0].Add("job-id", IppValue.OfInteger(jobId)).Add("requested-attributes", Keywords(JobAttributes));
        IppMessage response = await SendAsync(request, null, null, cancellationToken).ConfigureAwait(false);
        IppAttributeGroup job = response.FirstGroup(IppGroupTag.Job) ?? throw IppCodec.Malformed("the response has no job attributes.");
        return IppAttributeMapper.Job(job, jobId);
    }

    /// <summary>Lists jobs the printer reports (Get-Jobs).</summary>
    /// <param name="which">Active or retained terminal jobs.</param>
    /// <param name="limit">Maximum number of jobs, from 1 through 1000.</param>
    /// <param name="cancellationToken">Cancels the request.</param>
    public async Task<IReadOnlyList<IppJobInfo>> GetJobsAsync(IppWhichJobs which = IppWhichJobs.NotCompleted, int limit = 100, CancellationToken cancellationToken = default) {
        if (!OfficeRuntimeCompatibility.IsDefined(which)) throw new ArgumentOutOfRangeException(nameof(which));
        if (limit is < 1 or > 1000) throw new ArgumentOutOfRangeException(nameof(limit));
        IppMessage request = NewRequest(IppOperation.GetJobs);
        request.Groups[0]
            .Add("limit", IppValue.OfInteger(limit))
            .Add("which-jobs", IppValue.OfString(IppValueTag.Keyword, which == IppWhichJobs.Completed ? "completed" : "not-completed"))
            .Add("requested-attributes", Keywords(JobAttributes));
        IppMessage response = await SendAsync(request, null, null, cancellationToken).ConfigureAwait(false);
        var jobs = new List<IppJobInfo>();
        foreach (IppAttributeGroup group in response.GroupsOf(IppGroupTag.Job)) {
            if (group["job-id"]?.First is { Tag: IppValueTag.Integer } id && id.Integer > 0) jobs.Add(IppAttributeMapper.Job(group, id.Integer));
        }
        return jobs;
    }

    /// <summary>Lists the queues a CUPS scheduler hosts (CUPS-Get-Printers and CUPS-Get-Default). The client URI addresses the scheduler.</summary>
    /// <returns>Queue names with their class flag, and the default queue name when one is set.</returns>
    public async Task<(IReadOnlyList<(string Name, bool IsClass)> Queues, string? DefaultName)> GetCupsQueuesAsync(CancellationToken cancellationToken = default) {
        const int CupsPrinterClass = 0x1, StatusNotFound = 0x0406;
        var queues = new List<(string, bool)>();
        IppMessage request = NewRequest(IppOperation.CupsGetPrinters);
        request.Groups[0].Add("requested-attributes", Keywords("printer-name", "printer-type"));
        try {
            IppMessage response = await SendAsync(request, null, null, cancellationToken).ConfigureAwait(false);
            foreach (IppAttributeGroup group in response.GroupsOf(IppGroupTag.Printer)) {
                if (group["printer-name"]?.First?.Text is not { Length: > 0 } name) continue;
                int type = group["printer-type"]?.First is { Tag: IppValueTag.Enum or IppValueTag.Integer } value ? value.Integer : 0;
                queues.Add((name, (type & CupsPrinterClass) != 0));
            }
        } catch (IppException error) when (error.StatusCode == StatusNotFound) {
            // CUPS answers "No destinations added." with not-found.
        }
        string? defaultName = null;
        IppMessage defaultRequest = NewRequest(IppOperation.CupsGetDefault);
        defaultRequest.Groups[0].Add("requested-attributes", Keywords("printer-name"));
        try {
            IppMessage response = await SendAsync(defaultRequest, null, null, cancellationToken).ConfigureAwait(false);
            defaultName = response.FirstGroup(IppGroupTag.Printer)?["printer-name"]?.First?.Text;
        } catch (IppException error) when (error.StatusCode == StatusNotFound) {
        }
        return (queues, defaultName);
    }

    /// <summary>Cancels a job (Cancel-Job).</summary>
    /// <exception cref="IppException">The job does not exist, is already terminal (status 0x0407), or the request failed.</exception>
    public async Task CancelJobAsync(int jobId, CancellationToken cancellationToken = default) {
        if (jobId < 1) throw new ArgumentOutOfRangeException(nameof(jobId));
        IppMessage request = NewRequest(IppOperation.CancelJob);
        request.Groups[0].Add("job-id", IppValue.OfInteger(jobId));
        await SendAsync(request, null, null, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Polls a job until it is canceled, aborted or completed.</summary>
    /// <param name="jobId">Job to follow.</param>
    /// <param name="timeout">Longest wait, or <see cref="Timeout.InfiniteTimeSpan"/>.</param>
    /// <param name="pollInterval">Delay between queries; defaults to one second.</param>
    /// <param name="cancellationToken">Stops waiting; the job is not canceled.</param>
    /// <returns>The job in its terminal state.</returns>
    /// <exception cref="TimeoutException">The job was not terminal when the timeout elapsed.</exception>
    public async Task<IppJobInfo> WaitForJobAsync(int jobId, TimeSpan timeout, TimeSpan? pollInterval = null, CancellationToken cancellationToken = default) {
        if (jobId < 1) throw new ArgumentOutOfRangeException(nameof(jobId));
        TimeSpan interval = PrintJobPolling.Interval(timeout, pollInterval);
        return await PrintJobPolling.WaitAsync(token => GetJobAsync(jobId, token), job => job.IsTerminal, job => job.State.ToString(),
            jobId.ToString(System.Globalization.CultureInfo.InvariantCulture), timeout, interval, cancellationToken).ConfigureAwait(false);
    }

    /// <inheritdoc />
    public void Dispose() => _transport.Dispose();

    private IppMessage JobRequest(IppOperation operation, string documentFormat, IppJobOptions? options) {
        if (documentFormat is null || documentFormat.Length is 0 or > 255 || documentFormat.IndexOf('/') <= 0 || documentFormat.Any(c => c <= ' ' || c > '~'))
            throw new ArgumentException("A MIME media type such as application/pdf is required.", nameof(documentFormat));
        IppJobOptions job = (options ?? new IppJobOptions()).Snapshot();
        IppMessage request = NewRequest(operation);
        request.Groups[0]
            .Add("job-name", IppValue.OfString(IppValueTag.NameWithoutLanguage, job.JobName))
            .Add("ipp-attribute-fidelity", IppValue.OfBoolean(job.AttributeFidelity))
            .Add("document-format", IppValue.OfString(IppValueTag.MimeMediaType, documentFormat));
        IppAttributeMapper.AddJobTemplate(request, job);
        return request;
    }

    private IppMessage NewRequest(IppOperation operation) {
        var request = new IppMessage(2, 0, (short)operation, 0);
        IppAttributeGroup group = request.AddGroup(IppGroupTag.Operation)
            .Add("attributes-charset", IppValue.OfString(IppValueTag.Charset, "utf-8"))
            .Add("attributes-natural-language", IppValue.OfString(IppValueTag.NaturalLanguage, "en"))
            .Add("printer-uri", IppValue.OfString(IppValueTag.Uri, _printerUri));
        if (_options.RequestingUserName is { } user) group.Add("requesting-user-name", IppValue.OfString(IppValueTag.NameWithoutLanguage, user));
        return request;
    }

    private async Task<IppMessage> SendAsync(IppMessage request, RequestDocument? document, DeliveryState? state, CancellationToken cancellationToken) {
        Action? bodyStarted = state is null ? null : () => state.BodyStarted = true;
        int busyAttempts = 0, authenticationAttempts = 0;
        IppAuthenticator? authenticator = _options.Authenticator;
        while (true) {
            if (_useIpp11) {
                request.VersionMajor = 1;
                request.VersionMinor = 1;
            }
            request.RequestId = (Interlocked.Increment(ref _requestId) & int.MaxValue) | 1;
            bool replayable = document is null || document.CanReplay;
            IppMessage response;
            IppChallenge? answered = null;
            try {
                response = await _transport.SendAsync(request, document?.Stream, bodyStarted, _options.Timeout, _options.MaxResponseBytes, cancellationToken,
                    authenticator?.Authorization(_transport.HttpUri, out answered)).ConfigureAwait(false);
            } catch (IppException error) when (error.AuthenticationRequired) {
                // A 401 refuses the request before it is applied, so nothing streamed so far can print.
                if (state is not null) state.BodyStarted = false;
                var refusal = new IppRefusal(PrinterFailureReason.AuthenticationRequired, " Supply credentials through PrintServiceOptions.Credentials.");
                if (authenticator is not null && replayable && authenticationAttempts < 3 && authenticator.Accept(error.Challenges, _transport.HttpUri, answered, out refusal)) {
                    authenticationAttempts++;
                    document?.Rewind();
                    continue;
                }
                throw new IppException(error.Message + refusal.Message, refusal.Reason, definitive: true);
            }
            int status = (ushort)response.Code;
            if (status < 0x0100) return response;
            // A version error rejects the request before any processing, so it can be replayed once with IPP/1.1
            // when the document (if any) can be sent again.
            if (status == StatusVersionNotSupported && !_useIpp11 && replayable) {
                _useIpp11 = true;
                document?.Rewind();
                continue;
            }
            // A busy printer did not accept the request, so nothing streamed so far can print; waiting is not uncertain delivery.
            if (status == StatusBusy && replayable && busyAttempts < BusyRetryDelays.Count) {
                if (state is not null) state.BodyStarted = false;
                await Task.Delay(BusyRetryDelays[busyAttempts++], cancellationToken).ConfigureAwait(false);
                document?.Rewind();
                continue;
            }
            string? message = response.FirstGroup(IppGroupTag.Operation)?["status-message"]?.First?.Text;
            throw new IppException(
                $"The printer rejected {(IppOperation)request.Code} with status 0x{status:X4} ({IppAttributeMapper.StatusName(status)})"
                + (string.IsNullOrEmpty(message) ? "." : ": " + message), Reason(status, request), status) {
                UnsupportedAttributes = IppAttributeMapper.UnsupportedNames(response)
            };
        }
    }

    private static PrinterFailureReason Reason(int status, IppMessage request) => status switch {
        0x0402 or 0x0403 => PrinterFailureReason.AuthenticationRequired,
        0x0406 when (IppOperation)request.Code is not (IppOperation.GetJobAttributes or IppOperation.CancelJob) => PrinterFailureReason.PrinterNotFound,
        0x040A or 0x0411 => PrinterFailureReason.UnsupportedDocument,
        0x040B or 0x040E => PrinterFailureReason.UnsupportedSettings,
        _ => PrinterFailureReason.Rejected
    };

    private static IppValue[] Keywords(params string[] values) =>
        values.Select(value => IppValue.OfString(IppValueTag.Keyword, value)).ToArray();

    private sealed class DeliveryState {
        public bool BodyStarted;
    }

    /// <summary>A request's document and how to send it again: rewind a seekable stream, or open a new one when it is forward-only.</summary>
    private sealed class RequestDocument : IDisposable {
        private readonly Func<Stream>? _reopen;
        private readonly long _start;

        public RequestDocument(Stream stream, Func<Stream>? reopen) {
            Stream = stream;
            _reopen = reopen;
            _start = stream.CanSeek ? stream.Position : -1;
        }

        public Stream Stream { get; private set; }

        public bool CanReplay => _start >= 0 || _reopen is not null;

        public void Rewind() {
            if (_start >= 0) {
                Stream.Position = _start;
                return;
            }
            Stream.Dispose();
            // Keep no reference to the disposed stream if reopening throws, so Dispose does not close it again.
            Stream = Stream.Null;
            Stream = _reopen!();
        }

        /// <summary>Disposes the stream when the client opened it.</summary>
        public void Dispose() {
            if (_reopen is not null) Stream.Dispose();
        }
    }
}

/// <summary>Translates between IPP attributes and the public printing types.</summary>
internal static class IppAttributeMapper {
    public static IppPrinterCapabilities Capabilities(IppAttributeGroup printer) {
        int? maxCopies = printer["copies-supported"]?.Values.Where(v => v.Tag == IppValueTag.RangeOfInteger).Select(v => (int?)v.Second).FirstOrDefault();
        return new IppPrinterCapabilities {
            MakeAndModel = Text(printer["printer-make-and-model"]),
            State = EnumValue<IppPrinterState>(printer["printer-state"]) ?? IppPrinterState.Unknown,
            StateReasons = Strings(printer["printer-state-reasons"]).Where(reason => reason != "none").ToArray(),
            StateMessage = Text(printer["printer-state-message"]),
            DocumentFormats = Strings(printer["document-format-supported"]),
            Media = Strings(printer["media-supported"]),
            MediaDefault = Text(printer["media-default"]),
            MediaSizes = (printer["media-col-database"]?.Values ?? new List<IppValue>()).Select(Media).OfType<IppMedia>().ToArray(),
            MediaColDefault = printer["media-col-default"]?.First is { } mediaDefault ? Media(mediaDefault) : null,
            MediaSources = Strings(printer["media-source-supported"]),
            Sides = Strings(printer["sides-supported"]),
            SidesDefault = Text(printer["sides-default"]),
            ColorModes = Strings(printer["print-color-mode-supported"]),
            ColorModeDefault = Text(printer["print-color-mode-default"]),
            Resolutions = Resolutions(printer["printer-resolution-supported"]),
            ResolutionDefault = Resolutions(printer["printer-resolution-default"]).FirstOrDefault(),
            MaxCopies = maxCopies is > 0 ? maxCopies.Value : 1,
            Orientations = (printer["orientation-requested-supported"]?.Values ?? new List<IppValue>())
                .Where(v => v.Tag == IppValueTag.Enum && v.Integer is >= 3 and <= 6).Select(v => (IppOrientation)v.Integer).ToArray(),
            PrintScaling = Strings(printer["print-scaling-supported"]),
            PageRangesSupported = printer["page-ranges-supported"]?.First is { Tag: IppValueTag.Boolean, Boolean: true },
            PwgRasterResolutions = Resolutions(printer["pwg-raster-document-resolution-supported"]),
            PwgRasterTypes = Strings(printer["pwg-raster-document-type-supported"]),
            PwgRasterSheetBack = Text(printer["pwg-raster-document-sheet-back"]),
            IppVersions = Strings(printer["ipp-versions-supported"]),
            IsAcceptingJobs = printer["printer-is-accepting-jobs"]?.First is { Tag: IppValueTag.Boolean } accepting ? accepting.Boolean : null,
            Finishings = Enums(printer["finishings-supported"]).Where(value => value != 3).Distinct().ToArray(),
            PrintQualities = Enums(printer["print-quality-supported"]).Where(value => value is >= 3 and <= 5).Distinct().ToArray(),
            MediaTypes = Strings(printer["media-type-supported"]),
            MarginsSupported = new[] { "left", "right", "top", "bottom" }
                .Select(side => (IReadOnlyList<int>)Integers(printer["media-" + side + "-margin-supported"])).ToArray(),
            MediaRanges = MediaRanges(printer),
            UrfSupported = Strings(printer["urf-supported"]),
            PclmResolutions = Resolutions(printer["pclm-source-resolution-supported"]),
            PclmStripHeight = printer["pclm-strip-height-preferred"]?.First is { Tag: IppValueTag.Integer, Integer: > 0 } strip ? strip.Integer : null,
            PclmBackSide = Text(printer["pclm-raster-back-side"])
        };
    }

    /// <summary>Custom and roll ranges: media-col-database entries with a range dimension, and custom_min/custom_max and roll_min/roll_max keyword pairs.</summary>
    private static IReadOnlyList<IppMediaRange> MediaRanges(IppAttributeGroup printer) {
        var ranges = new List<IppMediaRange>();
        foreach (IppValue value in printer["media-col-database"]?.Values ?? new List<IppValue>()) {
            if (value.Members is not { } members || Member(members, "media-size")?.Members is not { } size) continue;
            (int, int)? x = Span(Member(size, "x-dimension")), y = Span(Member(size, "y-dimension"));
            if (x is not { } width || y is not { } height || (width.Item1 == width.Item2 && height.Item1 == height.Item2)) continue;
            bool roll = Member(members, "media-source")?.Text?.IndexOf("roll", StringComparison.Ordinal) >= 0;
            ranges.Add(new IppMediaRange(width.Item1, width.Item2, height.Item1, height.Item2, roll));
        }
        IReadOnlyList<string> keywords = Strings(printer["media-supported"]);
        foreach (string kind in new[] { "custom", "roll" }) {
            IppMedia? minimum = KeywordSize(keywords.FirstOrDefault(keyword => keyword.StartsWith(kind + "_min_", StringComparison.Ordinal)));
            IppMedia? maximum = KeywordSize(keywords.FirstOrDefault(keyword => keyword.StartsWith(kind + "_max_", StringComparison.Ordinal)));
            if (minimum is null || maximum is null) continue;
            var range = new IppMediaRange(minimum.Width, maximum.Width, minimum.Height, maximum.Height, kind == "roll");
            if (!ranges.Contains(range)) ranges.Add(range);
        }
        return ranges;
    }

    private static (int, int)? Span(IppValue? value) => value switch {
        { Tag: IppValueTag.Integer, Integer: > 0 } => (value.Integer, value.Integer),
        { Tag: IppValueTag.RangeOfInteger } when value.Integer > 0 && value.Second >= value.Integer => (value.Integer, value.Second),
        _ => null
    };

    /// <summary>The dimensions in a PWG self-describing name such as custom_max_8.5x14in, without reordering them.</summary>
    private static IppMedia? KeywordSize(string? keyword) {
        if (keyword is null) return null;
        System.Text.RegularExpressions.Match match = System.Text.RegularExpressions.Regex.Match(keyword, @"_(\d+(?:\.\d+)?)x(\d+(?:\.\d+)?)(mm|in)$",
            System.Text.RegularExpressions.RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        if (!match.Success) return null;
        double scale = match.Groups[3].Value == "mm" ? 100 : 2540;
        double width = double.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        double height = double.Parse(match.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture);
        return new IppMedia((int)Math.Round(width * scale), (int)Math.Round(height * scale));
    }

    public static IppJobInfo Job(IppAttributeGroup job, int id) {
        int? state = job["job-state"]?.First is { Tag: IppValueTag.Enum } value ? value.Integer : null;
        return new IppJobInfo(id, state is >= 3 and <= 9 ? (IppJobState)state.Value : IppJobState.Unknown) {
            Uri = Text(job["job-uri"]),
            StateReasons = Strings(job["job-state-reasons"]).Where(reason => reason != "none").ToArray(),
            StateMessage = Text(job["job-state-message"]),
            Name = Text(job["job-name"])
        };
    }

    public static IReadOnlyList<string> UnsupportedNames(IppMessage response) =>
        response.GroupsOf(IppGroupTag.Unsupported).SelectMany(group => group.Attributes).Select(attribute => attribute.Name).Distinct(StringComparer.Ordinal).ToArray();

    public static void AddJobTemplate(IppMessage request, IppJobOptions job) {
        var group = new IppAttributeGroup(IppGroupTag.Job);
        if (job.Copies is { } copies) group.Add("copies", IppValue.OfInteger(copies));
        if (job.Sides is { } sides) group.Add("sides", IppValue.OfString(IppValueTag.Keyword, sides));
        if (job.Media is { } media) group.Add("media", IppValue.OfString(IppValueTag.Keyword, media));
        if (job.MediaCol is { } mediaCol) group.Add("media-col", MediaCol(mediaCol));
        if (job.ColorMode is { } colorMode) group.Add("print-color-mode", IppValue.OfString(IppValueTag.Keyword, colorMode));
        if (job.Orientation is { } orientation) group.Add("orientation-requested", IppValue.OfEnum((int)orientation));
        if (job.PrintScaling is { } scaling) group.Add("print-scaling", IppValue.OfString(IppValueTag.Keyword, scaling));
        if (job.PageRanges is { } ranges) group.Add("page-ranges", ranges.Select(range => IppValue.OfRange(range.First, range.Last)).ToArray());
        if (job.Finishings is { } finishings) group.Add("finishings", finishings.Select(IppValue.OfEnum).ToArray());
        if (job.PrintQuality is { } quality) group.Add("print-quality", IppValue.OfEnum(quality));
        if (job.Resolution is { } resolution) group.Add("printer-resolution", IppValue.OfResolution(resolution.CrossFeed, resolution.Feed, (byte)resolution.Units));
        if (group.Attributes.Count > 0) request.Groups.Add(group);
    }

    public static IppValue MediaCol(IppMedia media) {
        var members = new List<IppAttribute>();
        if (media.Width > 0) {
            members.Add(new("media-size", IppValue.OfCollection(new[] {
                new IppAttribute("x-dimension", IppValue.OfInteger(media.Width)),
                new IppAttribute("y-dimension", IppValue.OfInteger(media.Height))
            })));
        }
        if (media.SizeName is { } name) members.Add(new("media-size-name", IppValue.OfString(IppValueTag.Keyword, name)));
        if (media.Source is { } source) members.Add(new("media-source", IppValue.OfString(IppValueTag.Keyword, source)));
        if (media.Type is { } type) members.Add(new("media-type", IppValue.OfString(IppValueTag.Keyword, type)));
        if (media.LeftMargin is { } left) members.Add(new("media-left-margin", IppValue.OfInteger(left)));
        if (media.TopMargin is { } top) members.Add(new("media-top-margin", IppValue.OfInteger(top)));
        if (media.RightMargin is { } right) members.Add(new("media-right-margin", IppValue.OfInteger(right)));
        if (media.BottomMargin is { } bottom) members.Add(new("media-bottom-margin", IppValue.OfInteger(bottom)));
        return IppValue.OfCollection(members);
    }

    /// <summary>Reads a media-col value with a fixed media-size; null for custom ranges or incomplete entries.</summary>
    public static IppMedia? Media(IppValue value) {
        if (value.Members is not { } members) return null;
        IppValue? size = Member(members, "media-size");
        if (size?.Members is not { } dimensions) return null;
        if (Member(dimensions, "x-dimension") is not { Tag: IppValueTag.Integer, Integer: > 0 } x
            || Member(dimensions, "y-dimension") is not { Tag: IppValueTag.Integer, Integer: > 0 } y) return null;
        return new IppMedia(x.Integer, y.Integer) {
            SizeName = Member(members, "media-size-name")?.Text ?? Member(members, "media-key")?.Text,
            Source = Member(members, "media-source")?.Text,
            Type = Member(members, "media-type")?.Text,
            LeftMargin = Integer(Member(members, "media-left-margin")),
            TopMargin = Integer(Member(members, "media-top-margin")),
            RightMargin = Integer(Member(members, "media-right-margin")),
            BottomMargin = Integer(Member(members, "media-bottom-margin"))
        };
    }

    public static string StatusName(int status) => status switch {
        0x0400 => "client-error-bad-request",
        0x0401 => "client-error-forbidden",
        0x0402 => "client-error-not-authenticated",
        0x0403 => "client-error-not-authorized",
        0x0404 => "client-error-not-possible",
        0x0405 => "client-error-timeout",
        0x0406 => "client-error-not-found",
        0x0407 => "client-error-gone",
        0x0408 => "client-error-request-entity-too-large",
        0x040A => "client-error-document-format-not-supported",
        0x040B => "client-error-attributes-or-values-not-supported",
        0x040D => "client-error-conflicting-attributes",
        0x040E => "client-error-compression-not-supported",
        0x0410 => "client-error-document-format-error",
        0x0500 => "server-error-internal-error",
        0x0501 => "server-error-operation-not-supported",
        0x0502 => "server-error-service-unavailable",
        0x0503 => "server-error-version-not-supported",
        0x0506 => "server-error-not-accepting-jobs",
        0x0507 => "server-error-busy",
        0x0508 => "server-error-job-canceled",
        _ => status >= 0x0500 ? "server error" : "client error"
    };

    private static IppValue? Member(IReadOnlyList<IppAttribute> members, string name) {
        foreach (IppAttribute member in members) {
            if (member.Name == name) return member.First;
        }
        return null;
    }

    private static int? Integer(IppValue? value) => value is { Tag: IppValueTag.Integer } ? value.Integer : null;

    private static string? Text(IppAttribute? attribute) => attribute?.Values.FirstOrDefault(value => value.Text is not null)?.Text;

    private static IReadOnlyList<int> Enums(IppAttribute? attribute) =>
        attribute is null ? Array.Empty<int>() : attribute.Values.Where(value => value.Tag == IppValueTag.Enum).Select(value => value.Integer).ToArray();

    private static IReadOnlyList<int> Integers(IppAttribute? attribute) =>
        attribute is null ? Array.Empty<int>() : attribute.Values.Where(value => value.Tag == IppValueTag.Integer).Select(value => value.Integer).ToArray();

    private static IReadOnlyList<string> Strings(IppAttribute? attribute) =>
        attribute is null ? Array.Empty<string>() : attribute.Values.Where(value => value.Text is not null).Select(value => value.Text!).ToArray();

    private static T? EnumValue<T>(IppAttribute? attribute) where T : struct, System.Enum {
        if (attribute?.First is not { Tag: IppValueTag.Enum } value) return null;
        T candidate = (T)(object)value.Integer;
        return OfficeRuntimeCompatibility.IsDefined(candidate) ? candidate : null;
    }

    private static IReadOnlyList<IppResolution> Resolutions(IppAttribute? attribute) =>
        attribute is null ? Array.Empty<IppResolution>() : attribute.Values
            .Where(value => value.Tag == IppValueTag.Resolution && value.Integer > 0 && value.Second > 0 && value.Units is 3 or 4)
            .Select(value => new IppResolution(value.Integer, value.Second, (IppResolutionUnits)value.Units)).ToArray();
}
