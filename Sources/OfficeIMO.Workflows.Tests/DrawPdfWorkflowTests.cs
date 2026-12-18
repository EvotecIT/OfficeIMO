using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odg.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed class DrawPdfWorkflowTests {
    [Fact]
    public async Task LosslessAcceptanceIncludesPdfSaveTimeLossesAndPreservesDestination() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-draw-pdf-loss-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string input = Path.Combine(directory, "source.fodg"), output = Path.Combine(directory, "result.pdf");
            var drawing = OdgDocument.Create();
            const string family = "Workflow Arabic", text = "مرحبا";
            drawing.AddPage("Unicode").Shapes.AddTextBox(new OfficeRect(OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), OfficeLength.Centimeters(12), OfficeLength.Centimeters(5)), string.Empty)
                .AddParagraph(text).FontFamily = family;
            drawing.Save(input, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
            byte[] font = OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFont(text.Select(c => (int)c).Distinct().ToArray());
            var options = new OdgPdfExportOptions {
                PdfOptions = new PdfCreateOptions()
                .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, font))
            };
            OfficeConversionReport baselineReport = null!;
            options.OnReport = r => baselineReport = r;
            PdfDocument baseline = drawing.ToPdf(options);
            baseline.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.True(baselineReport.HasLoss);
            byte[] original = { 1, 2, 3 };
            File.WriteAllBytes(output, original);
            var result = await new OfficeWorkflowRunner().RunAsync(new() {
                Operation = OfficeWorkflowOperation.Convert,
                InputPath = input,
                OutputPath = output,
                ConversionRouteId = "odg-pdf",
                FileConflict = OfficeFileConflictPolicy.Replace,
                ConversionOptions = new() {
                    LossPolicy = OfficeLossPolicy.Fail,
                    RouteOptions = new OfficeWorkflowRouteOptions { Draw = options }
                }
            });
            Assert.False(result.Succeeded);
            var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
            foreach (OfficeDiagnostic finding in baselineReport.Diagnostics.Where(d => d.LossKind != OfficeConversionLossKind.None))
                Assert.Contains(evidence.Diagnostics, d => d.Code == finding.Code && d.Format == finding.Format && d.LossKind == finding.LossKind);
            Assert.Equal(original, File.ReadAllBytes(output));
            Assert.Empty(Directory.GetFiles(directory, ".*.tmp"));
        } finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData(".odg")]
    [InlineData(".fodg")]
    public async Task DrawRoutesPublishAllPagesAndKeepSourceAndPdfEvidence(string extension) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-draw-workflow-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string input = Path.Combine(directory, "source" + extension), output = Path.Combine(directory, "result.pdf");
            var drawing = OdgDocument.Create();
            drawing.AddPage("First", OfficeLength.Points(360), OfficeLength.Points(220))
                .Shapes.AddTextBox(new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(200), OfficeLength.Points(60)), "WorkflowCaption");
            byte[] pixels = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.Blue));
            var caption = drawing.Pages[0].Shapes.AddImage(pixels, new OfficeRect(OfficeLength.Points(240), OfficeLength.Points(30), OfficeLength.Points(70), OfficeLength.Points(120)), new OdfImageOptions { FileName = "caption.png" }).AddParagraph("ImageCaption");
            caption.FontFamily = "Arial"; caption.FontSize = OfficeLength.Points(10);
            drawing.AddPage("Empty", OfficeLength.Points(180), OfficeLength.Points(120));
            if (extension == ".fodg") drawing.Save(input, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report }); else drawing.Save(input);
            byte[] before = File.ReadAllBytes(input);
            var result = await OfficeWorkflow.RunAsync((new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert,
                InputPath = input,
                OutputPath = output
,
                ConversionRouteId = OfficeWorkflowCatalog.Find(Path.GetExtension(input), Path.GetExtension(output), executableOnly: true)?.Id
            }));
            Assert.True(result.Succeeded, result.Summary);
            Assert.Equal("odg-pdf", OfficeWorkflowCatalog.Find(extension, ".pdf")?.Id);
            var read = PdfReadDocument.Open(File.ReadAllBytes(output));
            Assert.Equal(2, read.Pages.Count);
            Assert.Equal((180D, 120D), read.Pages[1].GetPageSizeInPoints());
            Assert.Contains("WorkflowCaption", read.ExtractText());
            Assert.Contains("ImageCaption", read.ExtractText());
            OfficeWorkflowConversionEvidence evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
            Assert.Equal("2", evidence.Facts["sourcePages"]);
            Assert.Equal(extension == ".fodg" ? "FODG" : "ODG", evidence.Facts["sourceFormat"]);
            Assert.Contains(evidence.Diagnostics, d => d.Location == "page:2:Empty");
            Assert.True(evidence.HasLoss);
            Assert.Contains(result.Diagnostics, d => d.Code == "conversion-output-reopened");
            Assert.Equal(before, File.ReadAllBytes(input));
            var preview = OfficeWorkflowRunner.PreviewDocument(before, extension);
            Assert.Equal(2, preview.Pages.Count);
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void DrawSettingsSnapshotAndMixedBatchSelectionStayRouteSpecific() {
        var settings = new OfficeConversionOptions {
            RouteOptions = new OfficeWorkflowRouteOptions { Draw = new OdgPdfExportOptions { ForPrint = false, PdfOptions = new PdfCreateOptions { MaxGeneratedPages = 3 } } }
        };
        OfficeConversionOptions copy = settings.ForRoute("odg-pdf");
        var native = Assert.IsType<OfficeWorkflowRouteOptions>(settings.RouteOptions).Draw!;
        var copied = Assert.IsType<OfficeWorkflowRouteOptions>(copy.RouteOptions).Draw!;
        native.PdfOptions.MaxGeneratedPages = 50; Assert.Equal(3, copied.PdfOptions.MaxGeneratedPages);
        Assert.Null(settings.ForRoute("txt-pdf").RouteOptions);
    }

    [Theory]
    [InlineData(".odg")]
    [InlineData(".fodg")]
    public async Task StrictDrawRejectionRetainsLossEvidenceAndPreservesDestination(string extension) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-draw-rejection-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string input = Path.Combine(directory, "source" + extension), output = Path.Combine(directory, "result.pdf");
            var drawing = OdgDocument.Create();
            drawing.Properties.Title = "Unprojected metadata";
            drawing.AddPage("Rejected");
            if (extension == ".fodg") drawing.Save(input, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report }); else drawing.Save(input);
            byte[] original = { 1, 2, 3 };
            File.WriteAllBytes(output, original);
            var result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert,
                InputPath = input,
                OutputPath = output,
                ConversionRouteId = "odg-pdf",
                FileConflict = OfficeFileConflictPolicy.Replace,
                ConversionOptions = new OfficeConversionOptions {
                    RouteOptions = new OfficeWorkflowRouteOptions { Draw = new() { LossPolicy = OfficeLossPolicy.Fail } }
                }
            });
            Assert.False(result.Succeeded);
            var evidence = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence);
            Assert.True(evidence.HasLoss);
            Assert.Equal("1", evidence.Facts["sourcePages"]);
            Assert.Contains(evidence.Diagnostics, d => d.Location == "document-metadata");
            Assert.Contains(result.Diagnostics, d => d.Code == "ODF_SKIPPED" && d.Location == "document-metadata");
            Assert.Equal(original, File.ReadAllBytes(output));
        } finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PageAndSerializedOutputLimitsPreventPublication(bool pageLimit) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-draw-limit-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string input = Path.Combine(directory, "source.fodg"), output = Path.Combine(directory, "result.pdf");
            var drawing = OdgDocument.Create(); drawing.AddPage("One"); drawing.AddPage("Two"); drawing.Save(input, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
            var result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
                Operation = OfficeWorkflowOperation.Convert,
                InputPath = input,
                OutputPath = output,
                ConversionRouteId = "odg-pdf",
                Limits = new OfficeOperationLimits { MaxOutputBytes = pageLimit ? 1024 * 1024 : 64 },
                ConversionOptions = new OfficeConversionOptions {
                    RouteOptions = new OfficeWorkflowRouteOptions { Draw = new() { PdfOptions = new PdfCreateOptions { MaxGeneratedPages = pageLimit ? 1 : 2 } } }
                }
            });
            Assert.False(result.Succeeded);
            Assert.False(File.Exists(output));
            var facts = Assert.IsType<OfficeWorkflowConversionEvidence>(result.ConversionEvidence).Facts;
            Assert.Equal("2", facts["sourcePages"]);
            Assert.Equal(pageLimit ? "1" : "2", facts["maximumPages"]);
            if (!pageLimit) Assert.Equal(OfficeWorkflowFailureKind.OutputFailed, result.FailureKind);
        } finally { Directory.Delete(directory, true); }
    }
}