using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.Rtf.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed class OfficeConverterRegistrationTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RegisteredRtfRouteConvertsAndReopensEncryptedOutput(bool compress) {
        OfficeWorkflow.RegisterConversions();
        using var input = new MemoryStream(Encoding.ASCII.GetBytes(@"{\rtf1\ansi Registered RTF route}"));
        using var output = new MemoryStream();
        const string password = "synthetic-rtf-password";
        OfficeConversionReport report = await OfficeConverter.ConvertAsync(input, OfficeDocumentFormat.Rtf, output, OfficeDocumentFormat.Pdf,
            new OfficeConversionOptions { CompressPdfOutput = compress, RouteOptions = new OfficeWorkflowRouteOptions {
                Rtf = new RtfPdfExportOptions { PdfOptions = new PdfCreateOptions().Encryption(new PdfStandardEncryptionOptions(password)) }
            } });
        Assert.Equal(1, report.ItemsWritten);
        Assert.Equal(compress, report.Diagnostics.Any(item => item.Code == OfficeDiagnosticCodes.PdfOutputCompressed));
        using var document = PdfDocument.Load(new MemoryStream(output.ToArray()), new PdfLoadOptions { Password = password });
        Assert.Contains("Registered RTF route", document.ExtractText());
    }

    [Fact]
    public async Task RegisteredRtfBatchResumesAndRejectsChangedPhysicalSettingsAndAcceptancePolicy() {
        OfficeWorkflow.RegisterConversions();
        string root = Directory.CreateTempSubdirectory("officeimo-registered-batch-test-").FullName;
        try {
            string source = Path.Combine(root, "input.rtf"), output = Path.Combine(root, "output");
            File.WriteAllText(source, @"{\rtf1\ansi Checkpointed RTF route}", Encoding.ASCII);
            var options = new OfficeBatchOptions { InputPaths = new[] { source }, OutputDirectory = output,
                ResumeFrom = Path.Combine(output, ".batch.json"), TargetExtension = ".pdf",
                ConversionOptions = new OfficeConversionOptions { RouteOptions = new OfficeWorkflowRouteOptions {
                    Rtf = new RtfPdfExportOptions { PdfOptions = new PdfCreateOptions { DefaultFontSize = OfficeLength.Points(14), Theme = OfficeTheme.Modern,
                        DefaultTextColor = OfficeColor.FromNormalizedRgb(0.123456, 0.3, 0.6) } }
                } } };
            OfficeBatchReport first = await OfficeConverter.ConvertBatchAsync(options);
            Assert.True(first.Summary.Completed == 1, string.Join("\n", first.Items.Select(item => item.Summary)));
            OfficeBatchReport resumed = await OfficeConverter.ConvertBatchAsync(options);
            Assert.Equal(1, resumed.Summary.Reused);
            byte[] original = File.ReadAllBytes(Path.Combine(output, "input.pdf"));
            OfficeConversionOptions changedSize = options.ConversionOptions.Clone();
            var changedRoutes = Assert.IsType<OfficeWorkflowRouteOptions>(changedSize.RouteOptions);
            changedRoutes.Rtf!.PdfOptions!.DefaultFontSize = OfficeLength.Emus(OfficeLength.Points(14).ToEmus() + 1);
            OfficeBatchReport changed = await OfficeConverter.ConvertBatchAsync(options with { ConversionOptions = changedSize });
            Assert.Equal(1, changed.Summary.Failed);
            Assert.Equal(0, changed.Summary.Reused);
            Assert.Equal(original, File.ReadAllBytes(Path.Combine(output, "input.pdf")));
            OfficeConversionOptions changedColor = options.ConversionOptions.Clone();
            var colorRoutes = Assert.IsType<OfficeWorkflowRouteOptions>(changedColor.RouteOptions);
            colorRoutes.Rtf!.PdfOptions!.DefaultTextColor = OfficeColor.FromNormalizedRgb(0.12345601, 0.3, 0.6);
            OfficeBatchReport colorRejected = await OfficeConverter.ConvertBatchAsync(options with { ConversionOptions = changedColor });
            Assert.Equal(1, colorRejected.Summary.Failed);
            Assert.Equal(0, colorRejected.Summary.Reused);
            Assert.Equal(original, File.ReadAllBytes(Path.Combine(output, "input.pdf")));
            OfficeConversionOptions changedPolicy = options.ConversionOptions.Clone();
            changedPolicy.LossPolicy = OfficeLossPolicy.Fail;
            OfficeBatchReport rejected = await OfficeConverter.ConvertBatchAsync(options with { ConversionOptions = changedPolicy });
            Assert.Equal(1, rejected.Summary.Failed);
            Assert.Equal(0, rejected.Summary.Reused);
        } finally { Directory.Delete(root, true); }
    }

    // The routes run through the converter itself, the workflow runner and the PDF to HTML renderer.
    [Theory]
    [InlineData(OfficeDocumentFormat.Rtf, OfficeDocumentFormat.Pdf)]
    [InlineData(OfficeDocumentFormat.Pdf, OfficeDocumentFormat.Html)]
    public async Task AnOversizedOutputNamesTheLimitThatStoppedIt(OfficeDocumentFormat source, OfficeDocumentFormat target) {
        OfficeWorkflow.RegisterConversions();
        var rtf = OfficeIMO.Rtf.RtfDocument.Create();
        rtf.AddParagraph("Limited output");
        byte[] input = source == OfficeDocumentFormat.Rtf ? rtf.ToBytes() : OfficeIMO.Rtf.Pdf.RtfPdfConverterExtensions.ToPdf(rtf).ToBytes();
        using var output = new MemoryStream();

        Exception? error = await Record.ExceptionAsync(() => OfficeConverter.ConvertAsync(new MemoryStream(input), source, output, target,
            new OfficeConversionOptions { MaxOutputBytes = 50 }));

        while (error is not null and not OfficeLimitExceededException) error = error.InnerException;
        Assert.Equal("MaxOutputBytes", Assert.IsType<OfficeLimitExceededException>(error).LimitName);
        Assert.Equal(0, output.Length);
    }

    // U+0378 is unassigned, so no font covers it. Whatever the source is, the PDF paints a mark, keeps the text and reports a loss.
    [Theory]
    [InlineData(".txt", null)]
    [InlineData(".md", null)]
    [InlineData(".html", "<p>Before \u0378 after</p>")]
    [InlineData(".adoc", null)]
    [InlineData(".tex", "\\documentclass{article}\\begin{document}Before \u0378 after\\end{document}")]
    [InlineData(".rtf", "{\\rtf1\\ansi Before \\u888? after}")]
    [InlineData(".eml", "Subject: Test\r\nMIME-Version: 1.0\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nBefore \u0378 after\r\n")]
    [InlineData(".ipynb", "{\"cells\":[{\"cell_type\":\"markdown\",\"metadata\":{},\"source\":\"Before \u0378 after\"}],\"metadata\":{},\"nbformat\":4,\"nbformat_minor\":4}")]
    [InlineData(".docx", null)]
    [InlineData(".doc", null)]
    [InlineData(".odt", null)]
    [InlineData(".xlsx", null)]
    [InlineData(".ods", null)]
    [InlineData(".pptx", null)]
    [InlineData(".odp", null)]
    public async Task EveryPdfExportTreatsACharacterNoFontCoversTheSame(string extension, string? text) {
        OfficeWorkflow.RegisterConversions();
        string folder = Directory.CreateTempSubdirectory("officeimo-uncovered-").FullName;
        try {
            string source = Path.Combine(folder, "source" + extension), target = Path.Combine(folder, "target.pdf");
            if (extension is ".docx" or ".doc" or ".odt" or ".xlsx" or ".ods" or ".pptx" or ".odp") {
                string seed = Path.Combine(folder, extension is ".xlsx" or ".ods" ? "seed.csv" : "seed.md");
                File.WriteAllText(seed, "Before \u0378 after\n");
                string? through = extension switch { ".doc" or ".odt" => ".docx", ".ods" => ".xlsx", ".odp" => ".pptx", _ => null };
                if (through != null) {
                    await OfficeConverter.ConvertAsync(seed, Path.Combine(folder, "through" + through));
                    seed = Path.Combine(folder, "through" + through);
                }
                await OfficeConverter.ConvertAsync(seed, source);
            } else File.WriteAllText(source, text ?? "Before \u0378 after\n");

            OfficeConversionReport report = await OfficeConverter.ConvertAsync(source, target);

            OfficeDiagnostic finding = Assert.Single(report.Diagnostics, item => item.Message.Contains("U+0378", StringComparison.Ordinal));
            Assert.Equal(OfficeDiagnosticCodes.TextGlyphReplaced, finding.Code);
            Assert.Equal(OfficeConversionLossKind.Approximation, finding.LossKind);
            using (PdfDocument saved = PdfDocument.Load(target))
                Assert.Contains("\u0378", saved.ExtractText(), StringComparison.Ordinal);

            File.WriteAllText(target, "keep");
            await Assert.ThrowsAnyAsync<OfficeConversionException>(() => OfficeConverter.ConvertAsync(source, target,
                new OfficeConversionOptions { LossPolicy = OfficeLossPolicy.Fail }));
            Assert.Equal("keep", File.ReadAllText(target));
        } finally { Directory.Delete(folder, true); }
    }
}
