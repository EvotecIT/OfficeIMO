using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using OfficeIMO.Pdf;

namespace OfficeIMO.Printing.Tests;

/// <summary>Rules that hold on every delivery path: encryption, credentials and settings the printer cannot apply.</summary>
public sealed class PrintPolicyTests {
    private const string Address = "ipp://printer.invalid/ipp/print";

    [Fact]
    public async Task RequiredEncryptionRefusesEveryCallToAnUnencryptedPrinter() {
        var service = new PrintService(new PrintServiceOptions { RequireEncryption = true });
        PrintJob job = Job();
        var options = new PrintDeliveryOptions { PrinterName = Address };
        foreach (Func<Task> call in new Func<Task>[] {
            () => service.GetCapabilitiesAsync(Address), () => service.GetPrinterStatusAsync(Address), () => service.GetJobAsync(Address, "1"),
            () => service.CancelJobAsync(Address, "1"), () => service.PreflightAsync(job, options), () => service.SubmitAsync(job, options)
        }) Assert.Equal(PrinterFailureReason.EncryptionRequired, (await Assert.ThrowsAsync<PrinterException>(call)).Reason);
    }

    [Fact]
    public async Task RequiredEncryptionDoesNotFallBackToTheCommandLineTools() {
        // A remote scheduler is reached through lp, whose connection cannot be checked.
        var service = new PrintService(CupsScheduler.FromEnvironment("print.example.invalid", _ => false), new PrintServiceOptions { RequireEncryption = true }.CreateSecurity());
        if (OperatingSystem.IsWindows()) return;
        PrinterException error = await Assert.ThrowsAsync<PrinterException>(() => service.SubmitAsync(Job(), new PrintDeliveryOptions { PrinterName = "office" }));
        Assert.Equal(PrinterFailureReason.EncryptionRequired, error.Reason);
    }

    [Fact]
    public async Task TheSameUnsupportedSettingsAreReportedByEveryPathAndRefusedWhenExactnessIsRequired() {
        var options = new PrintDeliveryOptions {
            PrinterName = "office", Duplex = PrintDuplex.LongEdge, PaperSourceId = "tray-9", MediaTypeId = "labels", Borderless = true, Finishings = { PrintFinishing.Punch }
        };
        PrintJob job = Job();
        PrintSettingKind[] expected = [PrintSettingKind.Duplex, PrintSettingKind.PaperSource, PrintSettingKind.MediaType, PrintSettingKind.Borderless, PrintSettingKind.Finishing];
        var printer = new IppPrinterCapabilities {
            DocumentFormats = ["application/pdf"], Media = ["iso_a4_210x297mm"], Sides = ["one-sided"], MediaSources = ["main"], MaxCopies = 9,
            MediaTypes = ["stationery"], Finishings = [(int)PrintFinishing.Staple]
        };
        var capabilities = new PrinterCapabilities {
            PrinterName = "office", Media = [new PrinterMedia("A4", "A4", OfficePageSizes.A4)], SupportsDuplex = false, SupportsBorderless = false,
            PaperSources = [new("main", "Main")], MediaTypes = [new("stationery", "Plain")], Finishings = [PrintFinishing.Staple]
        };
        IgnoredPrintSettings[] paths = [
            IppPdfPrinter.Plan(job.Plan, job.ContentKind, job.MaxPixelsPerImage, options, printer, "office").Ignored,
            CupsPdfPrinter.FindIgnored(job.Plan, options, capabilities),
            WindowsJobSettings.Resolve(options, capabilities, job.Plan).Ignored
        ];
        Assert.All(paths, ignored => Assert.Equal(expected, ignored.ToList().Select(setting => setting.Kind).OrderBy(kind => kind)));
        Assert.All(paths, ignored => ignored.ThrowIfExactRequired());

        // Nothing but the capability question reaches the printer when exact settings cannot be met.
        options.RequireExactSettings = true;
        int submitted = 0;
        IppPrinterEndpoint endpoint = IppPrinterEndpoint.ForUri(Address, new Uri(Address), () => new Handler(code => submitted += code == IppOperation.GetPrinterAttributes ? 0 : 1));
        PrinterException error = await Assert.ThrowsAsync<PrinterException>(() => PrintService.SubmitDirectAsync(endpoint, job, options, new PrinterCapabilityCache(), default));
        Assert.Equal(PrinterFailureReason.UnsupportedSettings, error.Reason);
        Assert.NotEmpty(error.Settings);
        Assert.Equal(0, submitted);
    }

    private static PrintJob Job() => PrintJob.Create(PdfDocument.Create(document => document.Page(page => page.Size(OfficePageSizes.A4))),
        new PrintLayoutOptions { PaperSize = OfficePageSizes.A4 });

    /// <summary>A printer that accepts PDF and lists no job settings.</summary>
    private sealed class Handler(Action<IppOperation> received) : HttpMessageHandler {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) {
            byte[] body = await request.Content!.ReadAsByteArrayAsync(cancellationToken);
            IppMessage message = IppCodec.Decode(body, body.Length, null, out _);
            received((IppOperation)message.Code);
            var reply = new IppMessage(message.VersionMajor, message.VersionMinor, 0, message.RequestId);
            reply.AddGroup(IppGroupTag.Operation)
                .Add("attributes-charset", IppValue.OfString(IppValueTag.Charset, "utf-8"))
                .Add("attributes-natural-language", IppValue.OfString(IppValueTag.NaturalLanguage, "en"));
            reply.AddGroup(IppGroupTag.Printer).Add("document-format-supported", IppValue.OfString(IppValueTag.MimeMediaType, "application/pdf"));
            var content = new ByteArrayContent(IppCodec.Encode(reply));
            content.Headers.ContentType = new MediaTypeHeaderValue("application/ipp");
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = content };
        }
    }
}
