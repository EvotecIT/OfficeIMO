using System.Text;
using System.Text.Json;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Tool.Commands.Pdf;
using OfficeIMO.Tool.Mcp;
using ModelContextProtocol.Protocol;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class PdfAutomationCommandTests {
    [Fact]
    public async Task ExtractionPreservesRelativeOrderAndRepeatsWithoutReplacingSource() {
        using var scope = new DirectoryScope();
        string source = scope.File("source.pdf"), destination = scope.File("extracted.pdf");
        CreatePdf(source, 3);
        byte[] original = await File.ReadAllBytesAsync(source);
        var copied = await Run(["extract", source, "--pages", "last,1,last", "--output", destination]);
        Assert.Equal(0, copied.Exit);
        var pages = PdfReadDocument.Open(await File.ReadAllBytesAsync(destination)).Pages;
        Assert.Equal(["Page 3", "Page 1", "Page 3"], pages.Select(page => page.ExtractText().Trim()));
        Assert.Equal(original, await File.ReadAllBytesAsync(source));
        var replaceSource = await Run(["extract", source, "--pages", "1", "--output", source, "--force"]);
        Assert.Equal((int)OfficeImoToolExitCode.Usage, replaceSource.Exit);
        Assert.Equal(original, await File.ReadAllBytesAsync(source));
        var existing = await Run(["extract", source, "--pages", "1", "--output", destination]);
        Assert.Equal((int)OfficeImoToolExitCode.Usage, existing.Exit);
    }

    [Fact]
    public async Task SplittingPublishesBoundedPartsAndRejectsAnOutputFolderContainingSource() {
        using var scope = new DirectoryScope();
        string source = scope.File("source.pdf"), destination = scope.File("parts");
        CreatePdf(source, 5);
        var result = await Run(["split", source, "--output-directory", destination, "--pages-per-document", "2"]);
        Assert.Equal(0, result.Exit);
        Assert.Equal([2, 2, 1], Directory.GetFiles(destination, "*.pdf").OrderBy(path => path).Select(path => PdfDocument.Load(path).Inspect().PageCount));
        using var json = JsonDocument.Parse(result.Output);
        Assert.Equal(3, json.RootElement.GetProperty("artifactCount").GetInt32());
        var unsafeFolder = await Run(["split", source, "--output-directory", scope.Root, "--force"]);
        Assert.Equal((int)OfficeImoToolExitCode.Usage, unsafeFolder.Exit);
        Assert.True(File.Exists(source));
        var limited = await Run(["split", source, "--output-directory", scope.File("too-many"), "--max-pages", "2"]);
        Assert.NotEqual(0, limited.Exit);
        Assert.False(Directory.Exists(scope.File("too-many")));
    }

    [Fact]
    public async Task DecryptionRequiresOwnerAuthorizationAndNeverReportsThePassword() {
        using var scope = new DirectoryScope();
        string source = scope.File("protected.pdf"), destination = scope.File("clear.pdf");
        byte[] clear = PdfDocument.Create(d => d.Page(p => p.Content(c => c.Item(i => i.Paragraph(t => t.AddText("Retained content")))))).ToBytes();
        byte[] protectedBytes = PdfDocument.Load(clear).Security.Encrypt(new("reader-secret") { OwnerPassword = "owner-secret" }).Pdf;
        await File.WriteAllBytesAsync(source, protectedBytes);
        string variable = "OFFICEIMO_PDF_TEST_" + Guid.NewGuid().ToString("N");
        try {
            Environment.SetEnvironmentVariable(variable, "reader-secret");
            var refused = await Run(["decrypt", source, "--output", destination, "--password-env", variable]);
            Assert.NotEqual(0, refused.Exit); Assert.False(File.Exists(destination));
            Environment.SetEnvironmentVariable(variable, "owner-secret");
            var result = await Run(["decrypt", source, "--output", destination, "--password-env", variable]);
            Assert.Equal(0, result.Exit);
            var reopened = PdfDocument.Load(destination);
            Assert.False(reopened.Inspect().Security.HasEncryption);
            Assert.Contains("Retained content", PdfReadDocument.Open(await File.ReadAllBytesAsync(destination)).Pages[0].ExtractText());
            Assert.DoesNotContain("owner-secret", result.Output + result.Error);
            Assert.DoesNotContain("reader-secret", refused.Output + refused.Error);
            Assert.Equal(protectedBytes, await File.ReadAllBytesAsync(source));
        } finally { Environment.SetEnvironmentVariable(variable, null); }
    }

    [Fact]
    public async Task RasterFlatteningRequiresAcknowledgementAndProducesSelectedImagePages() {
        using var scope = new DirectoryScope();
        string source = scope.File("source.pdf"), destination = scope.File("flattened.pdf");
        CreatePdf(source, 2);
        var refused = await Run(["flatten", source, "--output", destination]);
        Assert.Equal((int)OfficeImoToolExitCode.Usage, refused.Exit); Assert.False(File.Exists(destination));
        var result = await Run(["flatten", source, "--output", destination, "--pages", "last", "--dpi", "72", "--acknowledge-raster-output"]);
        Assert.Equal(0, result.Exit);
        var reopened = PdfDocument.Load(destination);
        Assert.Equal(1, reopened.Inspect().PageCount);
        Assert.True(string.IsNullOrWhiteSpace(PdfReadDocument.Open(await File.ReadAllBytesAsync(destination)).Pages[0].ExtractText()));
        Assert.Single(reopened.Images.GetPlacements());
        var limited = await Run(["flatten", source, "--output", scope.File("limited.pdf"), "--max-pixels-per-page", "1", "--acknowledge-raster-output"]);
        Assert.NotEqual(0, limited.Exit); Assert.False(File.Exists(scope.File("limited.pdf")));
    }

    [Fact]
    public async Task SearchableOcrPublishesTextThroughConfiguredProviderWithoutReturningRecognizedText() {
        using var scope = new DirectoryScope();
        string source = scope.File("scan.pdf"), destination = scope.File("searchable.pdf");
        PdfDocument.Create(d => { d.Page(p => p.Size(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(100)).Margin(global::OfficeIMO.OfficeLength.Points(10))); d.Page(p => p.Size(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(100)).Margin(global::OfficeIMO.OfficeLength.Points(10))); }).Save(source);
        int calls = 0;
        var catalog = new OcrEngineCatalog().Register(new FixtureProvider(request => { calls++; Assert.Equal(2, request.PageNumber); return Recognized(); }));
        var result = await Run(["ocr", source, "--output", destination, "--pages", "last", "--ocr-provider", "fixture", "--dpi", "72"], catalog);
        Assert.Equal(0, result.Exit); Assert.Equal(1, calls);
        var pages = PdfReadDocument.Open(await File.ReadAllBytesAsync(destination)).Pages;
        Assert.Equal(2, pages.Count); Assert.Contains("Recognized secret", pages[1].ExtractText());
        Assert.DoesNotContain("Recognized secret", result.Output + result.Error);
        using var json = JsonDocument.Parse(result.Output);
        Assert.Equal(1, json.RootElement.GetProperty("addedWordCount").GetInt32());
    }

    [Fact]
    public async Task AgentOcrRechecksTheRootBeforeStagingWhenAnOutputParentIsRedirected() {
        if (OperatingSystem.IsWindows()) return; // Windows symbolic-link creation requires separate host privilege.
        using var scope = new DirectoryScope();
        string allowed = scope.File("allowed"), outside = scope.File("outside");
        Directory.CreateDirectory(allowed); Directory.CreateDirectory(outside);
        string source = Path.Combine(allowed, "scan.pdf"), parent = Path.Combine(allowed, "output");
        PdfDocument.Create(d => d.Page(p => p.Size(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(100)).Margin(global::OfficeIMO.OfficeLength.Points(10)))).Save(source);
        var catalog = new OcrEngineCatalog().Register(new FixtureProvider(_ => {
            Directory.CreateSymbolicLink(parent, outside); return Recognized();
        }));
        var service = new OfficeImoAgentService(new AgentPathPolicy([allowed]), pdfOcrCatalog: catalog);
        var result = await service.SearchablePdfAsync(source, Path.Combine(parent, "copy.pdf"), "fixture", new() { Dpi = 72 });
        Assert.False(result.Succeeded); Assert.Empty(Directory.GetFileSystemEntries(outside));
        Assert.DoesNotContain("Recognized secret", AgentJson.Serialize(result));
    }

    [Fact]
    public async Task ImageExportReservesSpaceForItsOutputPathBeforePublishing() {
        using var scope = new DirectoryScope();
        string source = scope.File("source.pdf");
        CreatePdf(source, 1);
        var service = new OfficeImoAgentService(new AgentPathPolicy([scope.Root]));
        // Non-ASCII characters expand in the JSON reply while the path stays short on disk.
        string output = scope.File(new string('世', 80));
        await Assert.ThrowsAsync<AgentUsageException>(() => service.ExportImagesAsync(source, output, maxOutputCharacters: 512));
        Assert.False(Directory.Exists(output));
    }

    [Fact]
    public async Task AgentReportsRemainBoundedAndOutsideOutputsAreRejectedBeforeMutation() {
        using var scope = new DirectoryScope();
        string allowed = scope.File("allowed"); Directory.CreateDirectory(allowed);
        string source = Path.Combine(allowed, "source.pdf"); CreatePdf(source, 8);
        var service = new OfficeImoAgentService(new AgentPathPolicy([allowed]));
        var result = await service.SplitPdfAsync(source, Path.Combine(allowed, "parts"), 1, new(), 512);
        Assert.True(result.Succeeded); Assert.Equal(8, result.ArtifactCount); Assert.True(result.Truncated);
        Assert.True(AgentJson.Serialize(result).Length <= 512);
        await Assert.ThrowsAsync<UnauthorizedAccessException>(() => service.PdfAsync(source, scope.File("outside.pdf"), "extract", new() { Pages = "1" }));
        Assert.False(File.Exists(scope.File("outside.pdf")));
        await Assert.ThrowsAsync<AgentUsageException>(() => service.PdfAsync(source, source, "extract", new() { Pages = "1", Overwrite = true }));
        using var cancellation = new CancellationTokenSource(); cancellation.Cancel();
        var cancelled = await service.PdfAsync(source, Path.Combine(allowed, "cancelled.pdf"), "extract", new() { Pages = "1" }, cancellationToken: cancellation.Token);
        Assert.Equal("Canceled", cancelled.Status); Assert.False(File.Exists(Path.Combine(allowed, "cancelled.pdf")));
    }

    [Fact]
    public void ProviderDiscoveryWithLongEscapedIdsHonorsTheMinimumReportBudget() {
        using var scope = new DirectoryScope();
        var catalog = new OcrEngineCatalog();
        for (int i = 0; i < 30; i++) catalog.Register(new DiscoveryProvider(i.ToString("D2") + new string('é', 254)));
        var service = new OfficeImoAgentService(new AgentPathPolicy([scope.Root]), pdfOcrCatalog: catalog);
        var result = service.PdfOcrProviders(512);
        Assert.Equal(30, result.ProviderCount);
        Assert.Empty(result.ProviderIds);
        Assert.True(result.Truncated);
        Assert.True(AgentJson.Serialize(result).Length <= 512);
        Assert.Throws<AgentUsageException>(() => service.PdfOcrProviders(511));
    }

    [Fact]
    public async Task ProviderFactoryAccessErrorsDoNotExposePrivateMessagesThroughMcp() {
        using var scope = new DirectoryScope();
        string source = scope.File("source.pdf"), destination = scope.File("copy.pdf"); CreatePdf(source, 1);
        var catalog = new OcrEngineCatalog().Register(new RefusingProvider());
        var tools = new OfficeImoMcpTools(new OfficeImoAgentService(new AgentPathPolicy([scope.Root]), pdfOcrCatalog: catalog));
        var result = await tools.SearchablePdfAsync(source, destination, "refusing");
        Assert.True(result.IsError); Assert.False(File.Exists(destination));
        Assert.DoesNotContain("private-provider-message", string.Join(" ", result.Content.OfType<TextContentBlock>().Select(item => item.Text)));
    }

    [Fact]
    public async Task OptimizeEstimatesAndMeetsATargetSizeThroughTheCommandLineAndMcp() {
        using var scope = new DirectoryScope();
        string source = scope.File("scan.pdf"), destination = scope.File("small.pdf"), tiny = scope.File("tiny.pdf"), fromMcp = scope.File("mcp.pdf");
        await File.WriteAllBytesAsync(source, PdfWithPhoto());
        var tools = new OfficeImoMcpTools(new OfficeImoAgentService(new AgentPathPolicy([scope.Root])));

        var estimate = await Run(["optimize", source, "--estimate", "--image-quality", "low"]);
        var fitted = await Run(["optimize", source, "--output", destination, "--target-size", "20KB"]);
        var impossible = await Run(["optimize", source, "--output", tiny, "--target-size", "100"]);
        var mcp = await tools.OptimizePdfAsync(source, fromMcp, imageQuality: "low");

        Assert.Equal((0, 0, 0), (estimate.Exit, fitted.Exit, impossible.Exit));
        Assert.InRange(new FileInfo(destination).Length, 1, 20_000);
        Assert.True(Report(fitted.Output).GetProperty("targetSizeReached").GetBoolean());
        Assert.False(Report(impossible.Output).GetProperty("targetSizeReached").GetBoolean());
        Assert.Contains("target size cannot be reached", impossible.Error, StringComparison.Ordinal);
        Assert.True(Report(estimate.Output).GetProperty("estimated").GetBoolean());
        Assert.Equal(new FileInfo(fromMcp).Length, Report(estimate.Output).GetProperty("optimizedBytes").GetInt64());
        Assert.False(mcp.IsError ?? false);
        Assert.True((await tools.OptimizePdfAsync(source, imageQuality: "low")).IsError);
        Assert.Equal((int)OfficeImoToolExitCode.Usage, (await Run(["optimize", source, "--output", scope.File("bad.pdf"), "--target-size", "1GB"])).Exit);

        static JsonElement Report(string output) {
            using var json = JsonDocument.Parse(output);
            return json.RootElement.GetProperty("optimization").Clone();
        }
    }

    private static byte[] PdfWithPhoto() {
        const int size = 500;
        var random = new Random(7);
        var pixels = new char[size * size * 3];
        for (int index = 0; index < pixels.Length; index++)
            pixels[index] = (char)(110 + Math.Sin(index % (size * 3) / 90D) * 70 + random.Next(-6, 7));
        return Encoding.Latin1.GetBytes("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R /Resources << /XObject << /Im 5 0 R >> >> >>\nendobj\n" +
            "4 0 obj\n<< /Length 31 >>\nstream\nq 120 0 0 120 40 40 cm /Im Do Q\nendstream\nendobj\n" +
            "5 0 obj\n<< /Type /XObject /Subtype /Image /Width 500 /Height 500 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length " + pixels.Length + " >>\nstream\n" +
            new string(pixels) + "\nendstream\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n");
    }

    [Fact]
    public async Task PdfAConversionListsChangesAndARefusalExitsAsUnsupportedWithoutWriting() {
        using var scope = new DirectoryScope();
        string source = scope.File("source.pdf"), destination = scope.File("archive.pdf"), refused = scope.File("refused.pdf");
        await File.WriteAllBytesAsync(source, PdfWithAttachment());

        var converted = await Run(["convert-to-pdfa", source, "--output", destination, "--profile", "2b", "--attachments", "remove"]);
        var refusal = await Run(["convert-to-pdfa", source, "--output", refused, "--attachments", "refuse"]);

        Assert.Equal(0, converted.Exit);
        Assert.Equal(2, PdfReadDocument.Open(await File.ReadAllBytesAsync(destination)).XmpMetadata?.PdfAPart);
        using (var json = JsonDocument.Parse(converted.Output)) {
            JsonElement report = json.RootElement.GetProperty("pdfA");
            Assert.Equal("PDF/A-2b", report.GetProperty("profile").GetString());
            Assert.Contains(report.GetProperty("changes").EnumerateArray(), change => change.GetProperty("code").GetString() == "EmbeddedFileRemoved" &&
                change.GetProperty("objectNumber").GetInt32() == 5);
        }
        Assert.Contains("change EmbeddedFileRemoved", converted.Error, StringComparison.Ordinal);
        Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, refusal.Exit);
        Assert.Contains("violation EmbeddedFileNotAllowed", refusal.Error, StringComparison.Ordinal);
        Assert.False(File.Exists(refused));
    }

    [Fact]
    public async Task PdfAConversionEitherFitsItsBudgetOrIsRefusedBeforeWritingAndKeepsTheCompleteReport() {
        using var scope = new DirectoryScope();
        string source = scope.File("source.pdf"); await File.WriteAllBytesAsync(source, PdfWithAttachment());
        var service = new OfficeImoAgentService(new AgentPathPolicy([scope.Root]));
        // The smallest budget a short destination needs, plus half the path growth the loop adds.
        int budget = 512;
        while (true) {
            try { await service.ConvertToPdfAAsync(source, scope.File("b" + budget + ".pdf"), new PdfAWorkflowSettings(), new(), budget); break; }
            catch (AgentUsageException) { budget += 8; }
        }
        budget += 240;
        int converted = 0;
        // Destinations of growing length cross the point where only the PDF/A report no longer fits.
        int refused = 0;
        for (int length = 1; length <= 480; length += 3) {
            string folder = Directory.CreateDirectory(scope.File(length + new string('d', Math.Max(0, length - 240)))).FullName;
            string destination = Path.Combine(folder, new string('a', Math.Min(length, 240)) + ".pdf");
            AgentPdfAReport? complete = null;
            AgentPdfWorkflowResult result;
            try {
                result = await service.ConvertToPdfAAsync(source, destination, new PdfAWorkflowSettings(), new(), budget, report => complete = report);
            } catch (AgentUsageException) {
                Assert.False(File.Exists(destination));
                refused++;
                continue;
            }
            converted++;
            Assert.True(result.Succeeded);
            Assert.True(AgentJson.Serialize(result).Length <= budget);
            Assert.NotNull(complete);
            Assert.Equal(complete!.ChangeCount, complete.Changes.Count);
            Assert.Equal(complete.ChangeCount, result.PdfA!.ChangeCount);
        }
        Assert.True(converted > 0 && refused > 0, $"converted={converted} refused={refused} budget={budget}");
    }

    [Fact]
    public async Task PdfAConversionThroughMcpReadsFontsOnlyWithinAllowedRoots() {
        using var scope = new DirectoryScope();
        string allowed = Directory.CreateDirectory(scope.File("allowed")).FullName;
        string source = Path.Combine(allowed, "source.pdf"), destination = Path.Combine(allowed, "archive.pdf"), outsideFont = scope.File("font.ttf");
        await File.WriteAllBytesAsync(source, PdfWithAttachment());
        await File.WriteAllBytesAsync(outsideFont, [0, 1, 0, 0]);
        var tools = new OfficeImoMcpTools(new OfficeImoAgentService(new AgentPathPolicy([allowed])));

        var outside = await tools.ConvertToPdfAAsync(source, destination, fonts: ["Archive Sans=" + outsideFont]);
        var converted = await tools.ConvertToPdfAAsync(source, destination, profile: "3b");

        Assert.True(outside.IsError);
        Assert.False(converted.IsError);
        JsonElement report = converted.StructuredContent!.Value.GetProperty("pdfA");
        Assert.Equal("PDF/A-3b", report.GetProperty("profile").GetString());
        Assert.Equal(0, report.GetProperty("violationCount").GetInt32());
        Assert.Single(PdfDocument.Load(destination).Attachments.Extract());
    }

    // A vector-only page with one embedded file, so conversion does not depend on installed fonts.
    internal static byte[] PdfWithAttachment() {
        string[] objects = [
            "<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(data.xml) 5 0 R] >> >> >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << >> /Contents 4 0 R >>",
            "<< /Length 21 >>\nstream\n0 g 20 20 50 50 re f\n\nendstream",
            "<< /Type /Filespec /F (data.xml) /EF << /F 6 0 R >> >>",
            "<< /Type /EmbeddedFile /Length 7 >>\nstream\n<data/>\nendstream"
        ];
        var pdf = new System.Text.StringBuilder("%PDF-1.4\n");
        var offsets = new List<int>();
        for (int index = 0; index < objects.Length; index++) {
            offsets.Add(pdf.Length);
            pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int xref = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Length + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) pdf.Append(offset.ToString("0000000000", System.Globalization.CultureInfo.InvariantCulture)).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Size ").Append(objects.Length + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return System.Text.Encoding.ASCII.GetBytes(pdf.ToString());
    }

    private static async Task<(int Exit, string Output, string Error)> Run(string[] args, OcrEngineCatalog? catalog = null) {
        using var output = new StringWriter(); using var error = new StringWriter();
        int exit = await PdfCommand.RunAsync(args, output, error, ocrCatalog: catalog);
        return (exit, output.ToString(), error.ToString());
    }

    private static OcrResult Recognized() => new() {
        Provider = "fixture", Spans = [new OcrTextSpan { Text = "Recognized secret", Level = OcrTextSpanLevel.Word, Confidence = 1,
            CoordinateUnit = OcrCoordinateUnit.Points, Region = new() { X = 10, Y = 20, Width = 100, Height = 12 } }]
    };
    private sealed class FixtureProvider(Func<OcrRequest, OcrResult> recognize) : IOcrEngineProvider {
        public string Id => "fixture"; public string DisplayName => "Fixture";
        public OcrEngineCapabilities Capabilities => new() { SupportsWordSpans = true };
        public IOcrEngine Create(IReadOnlyDictionary<string, string> options) => new DelegateOcrEngine(Id, (request, _) => Task.FromResult(recognize(request)), Capabilities);
    }
    private sealed class RefusingProvider : IOcrEngineProvider {
        public string Id => "refusing"; public string DisplayName => "Refusing fixture";
        public OcrEngineCapabilities Capabilities => new();
        public IOcrEngine Create(IReadOnlyDictionary<string, string> options) => throw new UnauthorizedAccessException("private-provider-message");
    }
    private sealed class DiscoveryProvider(string id) : IOcrEngineProvider {
        public string Id => id;
        public string DisplayName => "Discovery fixture";
        public OcrEngineCapabilities Capabilities => new();
        public IOcrEngine Create(IReadOnlyDictionary<string, string> options) => throw new InvalidOperationException("Discovery does not execute a provider.");
    }
    internal static void CreatePdf(string path, int count) => PdfDocument.Create(d => {
        for (int index = 1; index <= count; index++) { int page = index;
            d.Page(p => p.Size(global::OfficeIMO.OfficeLength.Points(200 + page), global::OfficeIMO.OfficeLength.Points(100)).Margin(global::OfficeIMO.OfficeLength.Points(10)).Content(c => c.Item(i => i.Paragraph(t => t.AddText("Page " + page)))));
        }
    }).Save(path);
    private sealed class DirectoryScope : IDisposable {
        internal string Root { get; } = Path.Combine(Path.GetTempPath(), "officeimo-pdf-automation-" + Guid.NewGuid().ToString("N"));
        internal DirectoryScope() => Directory.CreateDirectory(Root);
        internal string File(string name) => Path.Combine(Root, name);
        public void Dispose() => Directory.Delete(Root, recursive: true);
    }
}
