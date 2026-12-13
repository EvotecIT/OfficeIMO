namespace OfficeIMO.Printing;

public sealed partial class PrintService {
    /// <inheritdoc />
    /// <remarks>IPP printers and CUPS queues are asked with Validate-Job, and Windows drivers with the job's device settings. A printer that cannot
    /// validate a job reports <see cref="PrintValidation.Capabilities"/> only.</remarks>
    public async Task<PrintPreflight> PreflightAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken cancellationToken = default) {
        PrintDeliveryOptions delivery = await ResolveAsync(job, options, cancellationToken).ConfigureAwait(false);
        return await PrinterException.GuardAsync(() => CheckAsync(job, delivery, cancellationToken)).ConfigureAwait(false);
    }

    private async Task<PrintPreflight> CheckAsync(PrintJob job, PrintDeliveryOptions options, CancellationToken token) {
        if (PrinterAddress.TryGetIppUri(options.Printer, nameof(options), out Uri? uri))
            return await CheckEndpointAsync(Endpoint(options.Printer, uri!), job, options, token).ConfigureAwait(false);
        if (OfficeRuntimeCompatibility.IsWindows) {
            if (WindowsDirectRoute.Applies(options) && await _direct.FindAsync(options.Printer, _security, _capabilities, token).ConfigureAwait(false) is { } device) {
                try {
                    PrintPreflight direct = await CheckEndpointAsync(device, job, options, token).ConfigureAwait(false);
                    if (direct.CanSubmit && !direct.Settings.Any(setting => setting.IsIgnored)) return direct;
                } catch (Exception error) when (IsDefinitiveRefusal(error)) {
                    // The device declined the request. The installed driver may support it.
                }
                token.ThrowIfCancellationRequested();
                ForgetDirect(options.Printer, device);
            }
            return await WindowsPdfPrinter.ValidateAsync(job, options, _capabilities, token).ConfigureAwait(false);
        }
        CupsPdfPrinter.IppQueueRoute? route = await CupsPdfPrinter.ResolveIppQueueAsync(_cups, options.Printer, token).ConfigureAwait(false);
        if (route is null) {
            _capabilities.Remove(options.Printer);
            return await CupsPdfPrinter.ValidateLpAsync(_cups, job, options, _capabilities, token).ConfigureAwait(false);
        }
        _capabilities.Set(options.Printer, new CupsPdfPrinter.CachedIppQueue(route.Endpoint, route.Printer));
        using (route.Client)
            return await ValidateIppAsync(route.Endpoint.PrinterName, route.Client, route.Printer, job, options, token).ConfigureAwait(false);
    }

    private async Task<PrintPreflight> CheckEndpointAsync(IppPrinterEndpoint endpoint, PrintJob job, PrintDeliveryOptions options, CancellationToken token) {
        using IppPrintClient client = endpoint.CreateClient();
        IppPrinterCapabilities printer = await client.GetCapabilitiesAsync(token).ConfigureAwait(false);
        _capabilities.Set(endpoint.PrinterName, printer);
        return await ValidateIppAsync(endpoint.PrinterName, client, printer, job, options, token).ConfigureAwait(false);
    }

    internal static async Task<PrintPreflight> ValidateIppAsync(string destination, IppPrintClient client, IppPrinterCapabilities printer,
        PrintJob job, PrintDeliveryOptions options, CancellationToken token) {
        IppPdfPrinter.RefuseOutputFile(options);
        IppDeliveryPlan plan = IppPdfPrinter.Plan(job.Plan, job.ContentKind, job.MaximumPixelsPerImage, options, printer, destination);
        PrintValidation validation = PrintValidation.IppValidateJob;
        bool refused = false;
        try {
            plan.Ignored.AddAttributes(await client.ValidateJobAsync(plan.DocumentFormat, plan.JobOptions, token).ConfigureAwait(false));
        } catch (IppException error) when (error.StatusCode == IppPdfPrinter.StatusOperationNotSupported) {
            validation = PrintValidation.Capabilities;
        } catch (IppException error) when (error.Reason == PrinterFailureReason.UnsupportedSettings) {
            plan.Ignored.AddAttributes(error.UnsupportedAttributes);
            refused = true;
        }
        string? sides = plan.Ignored.Contains(PrintSettingKind.Duplex) ? printer.SidesDefault : plan.JobOptions.Sides ?? printer.SidesDefault;
        PrintDuplex duplex = sides switch {
            "one-sided" => PrintDuplex.SingleSided,
            "two-sided-long-edge" => PrintDuplex.LongEdge,
            "two-sided-short-edge" => PrintDuplex.ShortEdge,
            _ => PrintDuplex.PrinterDefault
        };
        PrintArea? area = plan.Ignored.Contains(PrintSettingKind.Paper) ? null : ImageableArea(printer, job.Plan.Sheets[0], options, plan.Ignored);
        return PrintPreflight.Create(job, options, destination, validation, duplex, plan.Ignored.ToList(), area, refused);
    }

    private static PrintArea? ImageableArea(IppPrinterCapabilities printer, PrintSheet sheet, PrintDeliveryOptions options, IgnoredPrintSettings ignored) {
        const double unit = 72d / 2540;
        double width = sheet.PaperSize.Width.ToPoints(), height = sheet.PaperSize.Height.ToPoints();
        if (options.Borderless && !ignored.Contains(PrintSettingKind.Borderless)) return new(0, 0, width, height);
        string? source = ignored.Contains(PrintSettingKind.PaperSource) ? null : options.PaperSourceId;
        string? type = ignored.Contains(PrintSettingKind.MediaType) ? null : options.MediaTypeId;
        var areas = new List<PrintArea>();
        foreach (var media in printer.MediaSizes) {
            if (source != null && media.Source != source || type != null && media.Type != type) continue;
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
