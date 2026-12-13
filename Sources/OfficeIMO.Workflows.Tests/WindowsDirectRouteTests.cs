using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Workflows.Tests;

public sealed class WindowsDirectRouteTests {
    [Theory]
    [InlineData("http://printer.local:631/ipp/print", null, null, "")]
    [InlineData("https://printer.local/ipp/print", null, null, "ipps://printer.local:443/ipp/print")]
    [InlineData("ipps://10.0.0.5/ipp/print", null, null, "ipps://10.0.0.5/ipp/print")]
    [InlineData("WSD-8a01776e-86e6-46b3-b4a2-7eb4f12e5d7a", "http://192.168.1.20:3911/", null, "ipps://192.168.1.20/ipp/print")]
    [InlineData("IP_10.0.0.7", null, "10.0.0.7", "ipps://10.0.0.7/ipp/print")]
    [InlineData("WSD-8a01776e", "Second floor", null, "")]
    [InlineData("USB001", null, null, "")]
    [InlineData("PORTPROMPT:", null, null, "")]
    public void QueuePortsBecomePrinterUris(string port, string? location, string? tcpHost, string expected) {
        Assert.Equal(expected, string.Join(" ", WindowsPrinterAddress.Candidates(port, location, tcpHost).Select(uri => uri.AbsoluteUri)));
    }

    [Fact]
    public async Task TheFirstAddressThatAcceptsPdfIsUsedAndRemembered() {
        var asked = new List<string>();
        Func<HttpMessageHandler> handler = () => Printer(request => {
            asked.Add(request.RequestUri!.Scheme);
            return "application/pdf";
        });
        int lookups = 0;
        var route = new WindowsDirectRoute((_, _) => { lookups++; return [new("ipps://192.168.1.20/ipp/print"), new("ipp://192.168.1.20/ipp/print")]; }, createHandler: handler);
        var capabilities = new PrinterCapabilityCache();

        IppPrinterEndpoint? first = await route.FindAsync("Office", IppSecurity.None, capabilities, default);
        IppPrinterEndpoint? second = await route.FindAsync("Office", IppSecurity.None, capabilities, default);

        Assert.Equal("ipps://192.168.1.20/ipp/print", first?.PrinterName);
        Assert.Equal(first!.PrinterName, second?.PrinterName);
        Assert.Null(first.RequestTimeout);
        Assert.Equal(new[] { "https" }, asked);
        Assert.Equal(1, lookups);
        Assert.True(capabilities.TryGet(first.PrinterName, out IppPrinterCapabilities stored));
        Assert.Contains("application/pdf", stored.DocumentFormats);
        route.Forget("Office");
        _ = await route.FindAsync("Office", IppSecurity.None, capabilities, default);
        Assert.Equal(2, lookups);
    }

    [Fact]
    public async Task FailedTlsProbeNeverTriesPlaintext() {
        var asked = new List<string>();
        var route = new WindowsDirectRoute((_, _) => [new("ipps://printer/"), new("ipp://printer/")],
            createHandler: () => Printer(request => {
                asked.Add(request.RequestUri!.Scheme);
                throw new HttpRequestException("Untrusted certificate");
            }));
        Assert.Null(await route.FindAsync("Office", IppSecurity.None, new PrinterCapabilityCache(), default));
        Assert.Equal(new[] { "https" }, asked);
    }

    [Fact]
    public async Task PrintersThatDoNotTakePdfKeepTheQueue() {
        int asked = 0;
        var route = new WindowsDirectRoute((_, _) => [new("ipps://192.168.1.21/ipp/print")],
            createHandler: () => Printer(_ => { asked++; return "image/pwg-raster"; }));

        Assert.Null(await route.FindAsync("Raster", IppSecurity.None, new PrinterCapabilityCache(), default));
        Assert.Null(await route.FindAsync("Raster", IppSecurity.None, new PrinterCapabilityCache(), default));
        Assert.Equal(1, asked);
        Assert.Null(await new WindowsDirectRoute((_, _) => []).FindAsync("Local", IppSecurity.None, new PrinterCapabilityCache(), default));
    }

    [Fact]
    public void QueueSpecificIdentifiersAndTheQueueRouteKeepTheDriver() {
        Assert.False(WindowsDirectRoute.Applies(new PrintDeliveryOptions { PrinterName = "Office" }));
        Assert.True(WindowsDirectRoute.Applies(new PrintDeliveryOptions { PrinterName = "Office", Route = PrintRoute.Automatic, Duplex = PrintDuplex.LongEdge }));
        Assert.False(WindowsDirectRoute.Applies(new PrintDeliveryOptions { PrinterName = "Office", Route = PrintRoute.Queue }));
        Assert.False(WindowsDirectRoute.Applies(new PrintDeliveryOptions { PrinterName = "Office", Route = PrintRoute.Automatic, PaperSourceId = "258" }));
        Assert.False(WindowsDirectRoute.Applies(new PrintDeliveryOptions { PrinterName = "Office", Route = PrintRoute.Automatic, MediaTypeId = "261" }));
        Assert.False(WindowsDirectRoute.Applies(new PrintDeliveryOptions { PrinterName = "Office", Route = PrintRoute.Automatic, OutputFilePath = "out.pdf" }));
        var plain = new PrintDeliveryOptions { PrinterName = "ipp://printer/ipp/print" };
        Assert.Equal(plain.PrinterName, plain.Snapshot().PrinterName);
        plain.RequireEncryptedIpp = true;
        Assert.Throws<InvalidOperationException>(() => plain.Snapshot());
        Assert.Throws<ArgumentOutOfRangeException>(() => new PrintDeliveryOptions { PrinterName = "Office", Route = (PrintRoute)7 }.Snapshot());
    }

    [WindowsOnlyFact]
    public async Task WindowsQueuesSendPdfToThePrinterAndFallBackWhenItRefusesBeforeAccepting() {
        byte[]? document = null;
        bool refuse = false;
        Func<HttpMessageHandler> handler = () => Printer(_ => "application/pdf", (message, body) => {
            if (refuse) return Reply(message, 0x040B, null); // client-error-document-format-not-supported
            document = body;
            return Reply(message, 0, job => job.Add("job-id", IppValue.OfInteger(12)).Add("job-state", IppValue.OfEnum(3)));
        });
        string queue = "OfficeIMO direct route " + Guid.NewGuid().ToString("N");
        var service = new PrintService(CupsScheduler.Local, null, new WindowsDirectRoute((_, _) => [new("ipps://192.168.1.22/ipp/print")], createHandler: handler));
        PrintJob job = PrintJob.Create(PdfDocument.Create(d => d.Page(page => page.Size(PdfPageSizes.A4))), new PrintPlanRequest { InputPath = "direct.pdf" });

        PrintSubmission receipt = await service.SubmitAsync(job, new PrintDeliveryOptions { PrinterName = queue, Route = PrintRoute.Automatic });

        Assert.Equal(("ipps://192.168.1.22/ipp/print", "12"), (receipt.PrinterName, receipt.JobId));
        using (var content = new MemoryStream()) {
            using (Stream source = job.OpenContent()) source.CopyTo(content);
            Assert.Equal(content.ToArray(), document);
        }
        // A refusal before the printer accepts the job hands it to the queue, which here does not exist.
        refuse = true;
        var queueError = await Assert.ThrowsAsync<ArgumentException>(() => service.SubmitAsync(job, new PrintDeliveryOptions { PrinterName = queue, Route = PrintRoute.Automatic }));
        Assert.Contains("not installed", queueError.Message);
        var preflightError = await Assert.ThrowsAsync<ArgumentException>(() => service.PreflightAsync(job,
            new PrintDeliveryOptions { PrinterName = queue, Route = PrintRoute.Automatic }));
        Assert.Contains("not installed", preflightError.Message);
    }

    private static HttpMessageHandler Printer(Func<HttpRequestMessage, string> formats, Func<IppMessage, byte[], IppMessage>? print = null) =>
        new FakeHandler(async request => {
            string format = formats(request);
            byte[] body = await request.Content!.ReadAsByteArrayAsync();
            IppMessage message = IppCodec.Decode(body, body.Length, null, out int offset);
            if (message.Code == (short)IppOperation.GetPrinterAttributes)
                return Reply(message, 0, null, printer => printer
                    .Add("document-format-supported", IppValue.OfString(IppValueTag.MimeMediaType, format))
                    .Add("printer-is-accepting-jobs", IppValue.OfBoolean(true)));
            return print?.Invoke(message, body.Skip(offset).ToArray()) ?? Reply(message, 0x0501, null);
        });

    private static IppMessage Reply(IppMessage request, short status, Action<IppAttributeGroup>? job, Action<IppAttributeGroup>? printer = null) {
        var response = new IppMessage(request.VersionMajor, request.VersionMinor, status, request.RequestId);
        response.AddGroup(IppGroupTag.Operation)
            .Add("attributes-charset", IppValue.OfString(IppValueTag.Charset, "utf-8"))
            .Add("attributes-natural-language", IppValue.OfString(IppValueTag.NaturalLanguage, "en"));
        if (job is not null) job(response.AddGroup(IppGroupTag.Job));
        if (printer is not null) printer(response.AddGroup(IppGroupTag.Printer));
        return response;
    }

    private sealed class FakeHandler(Func<HttpRequestMessage, Task<IppMessage>> send) : HttpMessageHandler {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) {
            var content = new ByteArrayContent(IppCodec.Encode(await send(request)));
            content.Headers.ContentType = new MediaTypeHeaderValue("application/ipp");
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = content };
        }
    }
}

public sealed class WindowsOnlyFactAttribute : FactAttribute {
    public WindowsOnlyFactAttribute() {
        if (!OperatingSystem.IsWindows()) Skip = "Windows queues exist only on Windows.";
    }
}
