using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfPageImageRendererBatchTests {
    [Fact]
    public void ScaleIsRelativeTo96DpiOnEveryPageImagePath() {
        byte[] pdf = BuildSinglePagePdf("0 0 10 10 re f");
        var options = new PdfImageExportOptions { Scale = 1.5D };

        PdfPageRenderResult rendered = Assert.Single(PdfDocument.Load(pdf).Render.Pages(options));
        OfficeImageExportResult exported = PdfReadDocument.Open(pdf).Pages[0].ToImage(options);

        Assert.True(rendered.Succeeded, string.Join(" ", rendered.Diagnostics));
        Assert.Equal(400, rendered.Width);
        Assert.Equal((rendered.Width, rendered.Height), (exported.Width, exported.Height));
    }

    [Fact]
    public void RenderPages_ReportsProgressInPageOrderWhenRenderingInParallel() {
        byte[] pdf = BuildTwoPagePdf();
        var progress = new List<OfficeProgress>();
        var options = new PdfImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            MaxDegreeOfParallelism = 2,
            Progress = new SynchronousProgress(progress.Add)
        };

        IReadOnlyList<PdfPageRenderResult> results = PdfDocument.Load(pdf).Render.Pages(options);

        Assert.Equal(new[] { 1, 2 }, results.Select(static result => result.PageNumber));
        Assert.Equal(new[] { 1, 2 }, progress.Where(static item => item.Stage == OfficeProgressStage.Completed)
            .Select(static item => item.CompletedCount));
    }

    [Fact]
    public void RenderedPageDoesNotDependOnThePageRenderedBefore() {
        var options = new PdfImageExportOptions { Scale = 2D };
        byte[] Render(string content) =>
            Assert.Single(PdfDocument.Load(BuildSinglePagePdf(content)).Render.Pages(options)).Bytes!;
        const string sparse = "0 0 1 rg 20 20 10 10 re f";

        byte[] first = Render(sparse);
        byte[] filled = Render("1 0 0 rg 0 0 5000 5000 re f");
        byte[] second = Render(sparse);

        Assert.NotEqual(first, filled);
        Assert.Equal(first, second);
    }

    private sealed class SynchronousProgress(Action<OfficeProgress> report) : IProgress<OfficeProgress> {
        public void Report(OfficeProgress value) => report(value);
    }

    [Fact]
    public void CapabilityManifest_IsStableAndSharesCodesWithPageDiagnostics() {
        PdfRenderCapabilityManifest manifest = PdfPageImageRenderer.GetCapabilityManifest();
        string json = manifest.ToJson();

        Assert.Equal("officeimo.pdf.render-capabilities.v1", manifest.Schema);
        Assert.Equal(manifest.Entries.OrderBy(static entry => entry.Id, StringComparer.Ordinal).Select(static entry => entry.Id), manifest.Entries.Select(static entry => entry.Id));
        Assert.Equal(manifest.Entries.Count, manifest.Entries.Select(static entry => entry.Id).Distinct(StringComparer.Ordinal).Count());
        Assert.Contains("\"schema\":\"officeimo.pdf.render-capabilities.v1\"", json, StringComparison.Ordinal);
        Assert.Contains(manifest.Entries, static entry => entry.SupportLevel == PdfRenderSupportLevel.Supported);
        Assert.Contains(manifest.Entries, static entry => entry.SupportLevel == PdfRenderSupportLevel.Simplified);
        Assert.Contains(manifest.Entries, static entry => entry.SupportLevel == PdfRenderSupportLevel.Unsupported);

        byte[] pdf = BuildSinglePagePdf("1 M /RelativeColorimetric ri 0.5 i /Tag MP 1 2 FuturePaint");
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg }));

        Assert.True(result.Succeeded, string.Join(" ", result.Diagnostics));
        Assert.DoesNotContain(result.CapabilityDiagnostics, static diagnostic => diagnostic.Subject == "M");
        Assert.Contains(manifest.Entries, static entry => entry.Id == "render.operator.rendering-intent" && entry.SupportLevel == PdfRenderSupportLevel.Supported);
        Assert.DoesNotContain(result.CapabilityDiagnostics, static diagnostic => diagnostic.Subject == "ri");
        Assert.Contains(result.CapabilityDiagnostics, static diagnostic => diagnostic.Code == "render.operator.flatness-simplified" && diagnostic.Subject == "i");
        Assert.Contains(result.CapabilityDiagnostics, static diagnostic => diagnostic.Code == "render.operator.marked-point-simplified" && diagnostic.Subject == "MP");
        Assert.Contains(result.CapabilityDiagnostics, static diagnostic => diagnostic.Code == "render.operator.unsupported" && diagnostic.Subject == "FuturePaint");
        Assert.All(result.CapabilityDiagnostics, diagnostic => Assert.Contains(manifest.Entries, entry => entry.Id == diagnostic.Code));
    }

    [Fact]
    public void RenderPages_RendersCallerOrderedSvgRangeWithPerPageReports() {
        byte[] pdf = BuildTwoPagePdf();

        IReadOnlyList<PdfPageRenderResult> results = PdfDocument.Load(pdf).Render.Pages(
            new PdfImageExportOptions { PageSelector = OfficePageSelector.Parse("2,1"), Format = global::OfficeIMO.OfficeImageExportFormat.Svg, Scale = 2D });

        Assert.Equal(new[] { 2, 1 }, results.Select(static result => result.PageNumber));
        Assert.All(results, result => {
            Assert.True(result.Succeeded, string.Join(" ", result.Diagnostics));
            Assert.StartsWith("<svg", Encoding.UTF8.GetString(result.Bytes!), StringComparison.Ordinal);
            Assert.True(result.Width > 1000);
            Assert.True(result.Height > 1500);
            Assert.True(result.Elapsed >= TimeSpan.Zero);
        });
    }

    [Fact]
    public void RenderPages_SupportsThumbnailsCancellationAndExplicitLimits() {
        byte[] pdf = BuildTwoPagePdf();
        IReadOnlyList<PdfPageRenderResult> thumbnails = PdfPageImageRenderer.RenderPages(
            pdf,
            new PdfImageExportOptions { PageSelector = OfficePageSelector.Parse("1-2"), MaxOutputWidth = 96, MaxOutputHeight = 96 });

        Assert.All(thumbnails, result => {
            Assert.True(result.Succeeded, string.Join(" ", result.Diagnostics));
            Assert.True(Math.Max(result.Width, result.Height) <= 96);
            Assert.Equal(new byte[] { 137, 80, 78, 71 }, result.Bytes!.Take(4));
        });

        OfficeLimitExceededException pageLimit = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageImageRenderer.RenderPages(pdf, options: new PdfImageExportOptions { MaxOutputs = 1 }));
        Assert.Equal(nameof(PdfImageExportOptions.MaxOutputs), pageLimit.LimitName);

        PdfPageRenderResult pixelFailure = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            new PdfImageExportOptions {
                PageSelector = OfficePageSelector.Parse("1"), MaxRasterPixels = 10,
                RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw, ContinueOnError = true
            }));
        Assert.False(pixelFailure.Succeeded);
        Assert.Contains(pixelFailure.Diagnostics, diagnostic => diagnostic.Contains("raster export", StringComparison.OrdinalIgnoreCase));

        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() =>
            PdfPageImageRenderer.RenderPages(pdf, cancellationToken: cancellation.Token));
    }

    [Fact]
    public void RenderPages_EnforcesPerPageAndAggregateEncodedOutputBudgets() {
        byte[] pdf = BuildTwoPagePdf();

        OfficeLimitExceededException perPage = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageImageRenderer.RenderPages(
                pdf,
                new PdfImageExportOptions { PageSelector = OfficePageSelector.Parse("1"),
                    Format = global::OfficeIMO.OfficeImageExportFormat.Svg,
                    MaxOutputBytesPerPage = 1,
                    ContinueOnError = false
                }));
        Assert.Equal(nameof(PdfImageExportOptions.MaxOutputBytesPerPage), perPage.LimitName);

        OfficeLimitExceededException aggregate = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageImageRenderer.RenderPages(
                pdf,
                options: new PdfImageExportOptions {
                    Format = global::OfficeIMO.OfficeImageExportFormat.Svg,
                    MaxOutputBytes = 1
                }));
        Assert.Equal(nameof(PdfImageExportOptions.MaxOutputBytes), aggregate.LimitName);
    }

    [Fact]
    public void RenderPages_RejectedPageDoesNotUseTheAggregateOutputBudget() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText(string.Join(" ", Enumerable.Repeat("A busy first page with plenty of text.", 40))))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Short"))
            .ToBytes();
        var measure = new PdfImageExportOptions { Format = OfficeImageExportFormat.Png };
        long[] sizes = PdfDocument.Load(pdf).Render.Pages(measure).Select(static result => (long)result.Bytes!.Length).ToArray();
        Assert.True(sizes[0] > sizes[1]);

        // Page one fits the aggregate budget but not the per-page limit; once it is rejected, page two still fits.
        IReadOnlyList<PdfPageRenderResult> results = PdfDocument.Load(pdf).Render.Pages(new PdfImageExportOptions {
            Format = OfficeImageExportFormat.Png, MaxOutputBytes = sizes[0], MaxOutputBytesPerPage = sizes[1],
            MaxDegreeOfParallelism = 1, ContinueOnError = true
        });

        Assert.False(results[0].Succeeded);
        Assert.True(results[1].Succeeded);
    }

    [Fact]
    public void RenderPages_AppliesOneDeadlineToDocumentOpenAndEverySelectionOverload() {
        byte[] pdf = BuildTwoPagePdf();
        var timeout = TimeSpan.FromTicks(1);
        var options = new PdfImageExportOptions {
            Format = global::OfficeIMO.OfficeImageExportFormat.Svg,
            RenderTimeout = timeout
        };

        OfficeImageExportTimeoutException rangeTimeout = Assert.Throws<OfficeImageExportTimeoutException>(() =>
            PdfPageImageRenderer.RenderPages(pdf, options.ForPages("2,1")));
        OfficeImageExportTimeoutException selectorTimeout = Assert.Throws<OfficeImageExportTimeoutException>(() =>
            PdfDocument.Load(pdf).Render.Pages(options.ForPages("last..1")));

        Assert.Equal(timeout, rangeTimeout.Timeout);
        Assert.Equal(timeout, selectorTimeout.Timeout);
    }

    private static byte[] BuildTwoPagePdf() => PdfDocument.Create()
        .Paragraph(paragraph => paragraph.AddText("Batch page one"))
        .PageBreak()
        .Paragraph(paragraph => paragraph.AddText("Batch page two"))
        .ToBytes();

    private static byte[] BuildSinglePagePdf(string content) {
        int length = Encoding.ASCII.GetByteCount(content);
        return Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>", "stream",
            content, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 5 >>", "%%EOF"
        }));
    }
}
