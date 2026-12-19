using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfVisualComparerTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Gallery_DistinguishesMatchingVisualPagesFromStructuralDifferences(bool extraExpectedPage) {
        byte[] single = BuildPdf("Common page");
        byte[] multiple = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(180)) } })
            .Paragraph(paragraph => paragraph.AddText("Common page"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Extra page"))
            .ToBytes();
        PdfVisualComparisonReport report = PdfVisualComparer.Compare(
            extraExpectedPage ? multiple : single, extraExpectedPage ? single : multiple);

        Assert.False(report.IsMatch);
        Assert.True(Assert.Single(report.Pages).IsMatch);
        Assert.Equal(2, report.StructuralDifferences.Count);
        Assert.Equal(0, report.DifferentPageCount);
        Assert.Equal(0, report.IncompletePageCount);
        string gallery = report.ToHtmlGallery();
        Assert.Contains("1 visual match", gallery, StringComparison.Ordinal);
        Assert.Contains("0 visual differences", gallery, StringComparison.Ordinal);
        Assert.Contains("2 structural differences", gallery, StringComparison.Ordinal);
    }

    [Fact]
    public void Compare_ReportsPixelDifferencesThresholdsIgnoredRegionsAndGallery() {
        byte[] expected = BuildPdf("Expected visual text");
        byte[] actual = BuildPdf("Changed visual text");

        PdfVisualComparisonReport exact = PdfDocument.Load(expected).CompareVisual(actual);
        PdfVisualPageComparison page = Assert.Single(exact.Pages);
        var ignoredOptions = new PdfVisualComparisonOptions();
        ignoredOptions.IgnoredRegions.Add(new PdfPixelRegion(0, 0, page.Width, page.Height));
        PdfVisualComparisonReport ignored = PdfVisualComparer.Compare(expected, actual, options: ignoredOptions);
        PdfVisualComparisonReport threshold = PdfVisualComparer.Compare(expected, actual, options: new PdfVisualComparisonOptions {
            AllowedDifferenceRatio = 1D
        });
        string gallery = exact.ToHtmlGallery("Review proof");

        Assert.False(exact.IsMatch);
        Assert.False(page.IsMatch);
        Assert.Equal(1, exact.DifferentPageCount);
        Assert.Equal(0, exact.IncompletePageCount);
        Assert.True(page.DifferentPixels > 0);
        Assert.True(page.DifferenceRatio > 0D);
        Assert.True(page.MaximumChannelDifference > 0);
        Assert.NotEmpty(page.DiffPng);
        Assert.False(page.HasSizeDifference);
        Assert.True(page.ChangedBounds.HasValue);
        Assert.InRange(page.ChangedBounds!.Value.Width, 1, page.Width);
        Assert.InRange(page.ChangedBounds.Value.Height, 1, page.Height);
        Assert.Null(Assert.Single(ignored.Pages).ChangedBounds);
        Assert.True(ignored.IsMatch);
        Assert.True(threshold.IsMatch);
        Assert.Equal(0, ignored.DifferentPageCount);
        Assert.Equal(0, threshold.DifferentPageCount);
        Assert.Contains("Review proof", gallery, StringComparison.Ordinal);
        Assert.Equal(3, Count(gallery, "data:image/png;base64,"));
    }

    [Fact]
    public void Compare_ReportsPageCountAndDimensionStructureWithCenterAlignment() {
        byte[] expected = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(400)) } })
            .Paragraph(paragraph => paragraph.AddText("Page one"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Page two"))
            .ToBytes();
        byte[] actual = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(420)) } })
            .Paragraph(paragraph => paragraph.AddText("Page one"))
            .ToBytes();

        PdfVisualComparisonReport report = PdfVisualComparer.Compare(expected, actual, options: new PdfVisualComparisonOptions {
            Alignment = PdfVisualPageAlignment.Center,
            AllowedDifferenceRatio = 1D
        });

        Assert.False(report.IsMatch);
        Assert.Equal(2, report.ExpectedPageCount);
        Assert.Equal(1, report.ActualPageCount);
        Assert.Contains(report.StructuralDifferences, difference => difference.StartsWith("PageCount:", StringComparison.Ordinal));
        Assert.Contains(report.StructuralDifferences, difference => difference.StartsWith("Page 1 dimensions:", StringComparison.Ordinal));
        PdfVisualPageComparison page = Assert.Single(report.Pages);
        Assert.Equal(320, page.Width);
        Assert.Equal(420, page.Height);
        Assert.True(page.HasSizeDifference);
    }

    [Fact]
    public void SkippedPaintDoesNotCountAsAVisualMatch() {
        byte[] expected = UnsupportedOperatorPdf("UnknownPaintA");
        byte[] actual = UnsupportedOperatorPdf("UnknownPaintB");

        PdfVisualComparisonReport report = PdfVisualComparer.Compare(expected, actual);
        PdfVisualPageComparison page = Assert.Single(report.Pages);

        Assert.False(report.IsMatch);
        Assert.False(page.IsMatch);
        Assert.Equal(0, report.DifferentPageCount);
        Assert.Equal(1, report.IncompletePageCount);
        Assert.Equal(0, page.DifferentPixels);
        Assert.Contains(page.ExpectedCapabilityDiagnostics,
            diagnostic => diagnostic.Code == PdfRenderCapabilities.UnknownOperatorId);
        Assert.Contains("0 visual differences", report.ToHtmlGallery(), StringComparison.Ordinal);
        Assert.Contains("1 incomplete page", report.ToHtmlGallery(), StringComparison.Ordinal);
        Assert.Contains("warn\">Incomplete", report.ToHtmlGallery(), StringComparison.Ordinal);
        Assert.Contains(page.ActualCapabilityDiagnostics,
            diagnostic => diagnostic.Code == PdfRenderCapabilities.UnknownOperatorId);
    }

    [Fact]
    public void UnembeddedCustomFontDoesNotProveAVisualMatch() {
        const string content = "BT /F1 18 Tf 20 80 Td (Hello) Tj ET";
        byte[] pdf = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /CustomSans /Encoding /WinAnsiEncoding >>", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF", ""
        }));

        PdfVisualComparisonReport report = PdfVisualComparer.Compare(pdf, pdf);
        PdfVisualPageComparison page = Assert.Single(report.Pages);

        Assert.False(page.IsMatch);
        Assert.Equal(0, page.DifferentPixels);
        Assert.Equal(0, report.DifferentPageCount);
        Assert.Equal(1, report.IncompletePageCount);
        Assert.Contains(page.ExpectedCapabilityDiagnostics,
            diagnostic => diagnostic.Code == PdfRenderCapabilities.FontSubstitutionId);
        Assert.Contains("0 visual differences", report.ToHtmlGallery(), StringComparison.Ordinal);
        Assert.Contains("1 incomplete page", report.ToHtmlGallery(), StringComparison.Ordinal);
        Assert.Contains("warn\">Incomplete", report.ToHtmlGallery(), StringComparison.Ordinal);
        Assert.Equal(PdfPageChangeKind.ModifiedCandidate,
            Assert.Single(PdfPageChangeAnalyzer.Analyze(pdf, pdf).Changes).Kind);
    }

    [Fact]
    public void Compare_EnforcesPagePixelOutputAndCancellationBudgets() {
        byte[] pdf = BuildPdf("Bounded visual comparison");

        OfficeLimitExceededException pixels = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfVisualComparer.Compare(pdf, pdf, options: new PdfVisualComparisonOptions {
                MaxPixelsPerImage = 1
            }));
        Assert.Equal(nameof(PdfReadLimitKind.RenderPixels), pixels.LimitName);

        OfficeLimitExceededException output = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfVisualComparer.Compare(pdf, pdf, options: new PdfVisualComparisonOptions {
                MaxTotalOutputBytes = 1
            }));
        Assert.Equal(nameof(PdfReadLimitKind.RenderBytes), output.LimitName);

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() =>
            PdfVisualComparer.Compare(pdf, pdf, cancellationToken: cancellation.Token));
        Assert.Throws<OperationCanceledException>(() =>
            PdfDocument.Load(pdf).Proof.CompareVisual(PdfDocument.Load(pdf), cancellationToken: cancellation.Token));
    }

    [Fact]
    public void CompareRejectsIgnoredRegionWorkBeforeRasterizing() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400D), global::OfficeIMO.OfficeLength.Points(300D)) } })
            .Canvas(canvas => canvas.Text("Bounded ignored regions", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(200D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes();
        var options = new PdfVisualComparisonOptions();
        for (int index = 0; index < 3000; index++) {
            options.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 240, 180));
        }

        OfficeLimitExceededException failure = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfVisualComparer.Compare(pdf, pdf, options: options));

        Assert.Equal(nameof(PdfReadLimitKind.UnderstandingArtifacts), failure.LimitName);
    }

    [Fact]
    public void CompareChargesIgnoredRegionWorkForTheCombinedCanvas() {
        byte[] wide = PdfDocument.Create(new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(400D), global::OfficeIMO.OfficeLength.Points(40D)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D), Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D) }
        } })
            .Canvas(canvas => canvas.Text("A", global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D))).ToBytes();
        byte[] tall = PdfDocument.Create(new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(400D)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(0D), Bottom = global::OfficeIMO.OfficeLength.Points(0D), Left = global::OfficeIMO.OfficeLength.Points(0D), Right = global::OfficeIMO.OfficeLength.Points(0D) }
        } })
            .Canvas(canvas => canvas.Text("A", global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(10D), global::OfficeIMO.OfficeLength.Points(10D))).ToBytes();
        var options = new PdfVisualComparisonOptions();
        for (int index = 0; index < 4096; index++) options.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 1, 1));

        OfficeLimitExceededException failure = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfVisualComparer.Compare(wide, tall, options: options));

        Assert.Equal(nameof(PdfReadLimitKind.UnderstandingArtifacts), failure.LimitName);
    }

    [Fact]
    public void CompareDoesNotChargeSourceRastersAsIgnoredRegionWork() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(500D), global::OfficeIMO.OfficeLength.Points(500D)) } })
            .Canvas(canvas => canvas.Text("A", global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D), global::OfficeIMO.OfficeLength.Points(20D))).ToBytes();
        var options = new PdfVisualComparisonOptions();
        for (int index = 0; index < 300; index++) options.IgnoredRegions.Add(new PdfPixelRegion(0, 0, 500, 500));

        Assert.Single(PdfVisualComparer.Compare(pdf, pdf, options: options).Pages);
    }

    [Fact]
    public void ComparisonGallery_EnforcesUtf8OutputAndCancellationBudgetsDuringRendering() {
        byte[] pdf = BuildPdf("Bounded gallery");
        PdfVisualComparisonReport report = PdfVisualComparer.Compare(pdf, pdf);

        OfficeIMO.OfficeLimitExceededException output = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            report.ToHtmlGallery("Bounded gallery", maxOutputBytes: 256L));
        Assert.Contains("being rendered", output.Message, StringComparison.Ordinal);

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() =>
            report.ToHtmlGallery(
                "Cancelled gallery",
                maxOutputBytes: 1024L * 1024L,
                cancellationToken: cancellation.Token));
    }

    [Fact]
    public void CompareImages_IgnoresAntialiasedEdgesButNotChangedStrokes() {
        // The same block with a differently shaded antialiased left edge, as two renderers can produce.
        byte[] expected = Block(edge: 96, extraStroke: false);
        byte[] shiftedEdge = Block(edge: 160, extraStroke: false);
        byte[] changedStroke = Block(edge: 160, extraStroke: true);
        var plain = new PdfVisualComparisonOptions { ChannelTolerance = 48 };
        var edgeAware = new PdfVisualComparisonOptions { ChannelTolerance = 48, IgnoreAntialiasing = true };

        Assert.Equal(10, PdfVisualComparer.CompareImages(new[] { expected }, new[] { shiftedEdge }, plain).Pages[0].DifferentPixels);
        Assert.True(PdfVisualComparer.CompareImages(new[] { expected }, new[] { shiftedEdge }, edgeAware).IsMatch);
        PdfVisualPageComparison stroke = PdfVisualComparer.CompareImages(new[] { expected }, new[] { changedStroke }, edgeAware).Pages[0];
        Assert.Equal(30, stroke.DifferentPixels);
        Assert.Equal(new PdfPixelRegion(15, 5, 3, 10), stroke.ChangedBounds);
    }

    [Fact]
    public void CompareImages_ChargesDeclaredPngSizeBeforeDecoding() {
        byte[] oversized = Block(edge: 96, extraStroke: false);
        // Declare 60000 x 60000 pixels in the IHDR chunk without supplying that pixel data.
        oversized[16] = 0; oversized[17] = 0; oversized[18] = 0xEA; oversized[19] = 0x60;
        oversized[20] = 0; oversized[21] = 0; oversized[22] = 0xEA; oversized[23] = 0x60;

        OfficeLimitExceededException limit = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfVisualComparer.CompareImages(new[] { oversized }, new[] { oversized }));
        Assert.Equal(nameof(PdfReadLimitKind.RenderPixels), limit.LimitName);
    }

    private static byte[] Block(byte edge, bool extraStroke) {
        var image = new OfficeIMO.Drawing.OfficeRasterImage(20, 20, OfficeIMO.OfficeColor.White);
        for (int y = 5; y < 15; y++) {
            image.SetPixel(4, y, OfficeIMO.OfficeColor.FromRgb(edge, edge, edge));
            for (int x = 5; x < 13; x++) image.SetPixel(x, y, OfficeIMO.OfficeColor.Black);
            if (extraStroke) for (int x = 15; x < 18; x++) image.SetPixel(x, y, OfficeIMO.OfficeColor.Black);
        }
        return OfficeIMO.Drawing.OfficePngWriter.Encode(image);
    }

    private static byte[] BuildPdf(string text) => PdfDocument.Create(new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(180)) } })
        .Paragraph(paragraph => paragraph.AddText(text))
        .ToBytes();

    private static byte[] UnsupportedOperatorPdf(string operation) => System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
        "%PDF-1.4", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
        "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
        "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 180] /Contents 4 0 R >>", "endobj",
        "4 0 obj", "<< /Length " + operation.Length + " >>", "stream", operation, "endstream", "endobj",
        "trailer", "<< /Root 1 0 R /Size 5 >>", "%%EOF", ""
    }));

    private static int Count(string value, string token) {
        int count = 0;
        int index = 0;
        while ((index = value.IndexOf(token, index, StringComparison.Ordinal)) >= 0) {
            count++;
            index += token.Length;
        }

        return count;
    }
}
