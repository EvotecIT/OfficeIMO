namespace OfficeIMO.Workflows;

public sealed partial class PrintService {
    internal async Task<PrintPreflight> CheckAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken token) {
        if (PdfPrinterAddress.TryGetIppUri(options.PrinterName, nameof(options), out Uri? uri))
            return await CheckEndpointAsync(IppPrinterEndpoint.ForUri(options.PrinterName, uri!, null, _security), job, options, token).ConfigureAwait(false);
        if (OfficeRuntimeCompatibility.IsWindows) {
            if (WindowsDirectRoute.Applies(options) &&
                await _direct.FindAsync(options.PrinterName, _security, _capabilities, token).ConfigureAwait(false) is { } device) {
                try {
                    var direct = await CheckEndpointAsync(device, job, options, token).ConfigureAwait(false);
                    if (direct.CanSubmit) return direct;
                } catch (Exception error) when (error is IppException or NotSupportedException) {
                    // The discovered endpoint declined the request. The installed driver may support it.
                }
                token.ThrowIfCancellationRequested();
                _direct.Forget(options.PrinterName);
                _capabilities.Remove(device.PrinterName);
            }
            return await WindowsPdfPrinter.ValidateAsync(job, options, _capabilities, token).ConfigureAwait(false);
        }
        var route = await CupsPdfPrinter.ResolveIppQueueAsync(_cups, options.PrinterName, token).ConfigureAwait(false);
        if (route is null) {
            _capabilities.Remove(options.PrinterName);
            var caps = await CupsPdfPrinter.ValidateLpAsync(_cups, options, _capabilities, token).ConfigureAwait(false);
            return PrintServiceExtensions.CheckCapabilities(caps, job, options);
        }
        _capabilities.Set(options.PrinterName, new CupsPdfPrinter.CachedIppQueue(route.Endpoint, route.Printer));
        using (route.Client)
            return await ValidateIppAsync(route.Endpoint.PrinterName, route.Client, route.Printer, job, options, token).ConfigureAwait(false);
    }

    private async Task<PrintPreflight> CheckEndpointAsync(IppPrinterEndpoint endpoint, PrintJob job, PrintDeliveryOptions options, CancellationToken token) {
        using IppPrintClient client = endpoint.CreateClient();
        var printer = await client.GetCapabilitiesAsync(token).ConfigureAwait(false);
        _capabilities.Set(endpoint.PrinterName, printer);
        return await ValidateIppAsync(endpoint.PrinterName, client, printer, job, options, token).ConfigureAwait(false);
    }

    internal static async Task<PrintPreflight> ValidateIppAsync(string destination, IppPrintClient client, IppPrinterCapabilities printer,
        PrintJob job, PrintDeliveryOptions options, CancellationToken token) {
        if (!string.IsNullOrWhiteSpace(options.OutputFilePath)) throw new NotSupportedException("IPP cannot write a local file.");
        IppDeliveryPlan plan = IppPdfPrinter.Plan(job.Plan, job.ContentKind, job.MaximumPixelsPerImage, options, printer, destination);
        PrintValidation validation = PrintValidation.IppValidateJob;
        try {
            var unsupported = await client.ValidateJobAsync(plan.DocumentFormat, plan.JobOptions, token).ConfigureAwait(false);
            plan.Ignored.AddRange(unsupported);
        } catch (IppException error) when (error.StatusCode == 0x0501) {
            validation = PrintValidation.Capabilities;
        }
        string? sides = plan.Ignored.Contains("sides") ? printer.SidesDefault : plan.JobOptions.Sides ?? printer.SidesDefault;
        PrintDuplex duplex = sides switch {
            "one-sided" => PrintDuplex.SingleSided,
            "two-sided-long-edge" => PrintDuplex.LongEdge,
            "two-sided-short-edge" => PrintDuplex.ShortEdge,
            _ => PrintDuplex.PrinterDefault
        };
        PrintArea? area = plan.Ignored.Any(name => name is "media" or "media-col") ? null
            : ImageableArea(printer, job.Plan.Sheets[0], options);
        return PrintPreflight.Create(job, options, destination, validation, duplex, plan.Ignored, area);
    }

    private static PrintArea? ImageableArea(IppPrinterCapabilities printer, PrintSheet sheet, PrintDeliveryOptions options) {
        const double unit = 72d / 2540;
        double width = sheet.PaperSize.Width.ToPoints(), height = sheet.PaperSize.Height.ToPoints();
        if (options.Borderless) return new(0, 0, width, height);
        var areas = new List<PrintArea>();
        foreach (var media in printer.MediaSizes) {
            if (options.PaperSourceId != null && media.Source != options.PaperSourceId ||
                options.MediaTypeId != null && media.Type != options.MediaTypeId) continue;
            if (media.LeftMargin is not int left || media.RightMargin is not int right ||
                media.TopMargin is not int top || media.BottomMargin is not int bottom) continue;
            if (Math.Abs(media.Width * unit - Math.Min(width, height)) > 1 ||
                Math.Abs(media.Height * unit - Math.Max(width, height)) > 1) continue;
            if (width > height) (left, top, right, bottom) = (top, right, bottom, left);
            if (left < 0 || top < 0 || right < 0 || bottom < 0) continue;
            var area = new PrintArea(left * unit, top * unit, width - (left + (double)right) * unit, height - (top + (double)bottom) * unit);
            if (area.Width > 0 && area.Height > 0) areas.Add(area);
        }
        return areas.Distinct().Count() == 1 ? areas[0] : null;
    }
}
