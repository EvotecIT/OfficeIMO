using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordSharedPageLayoutTests {
    [Theory]
    [InlineData("word-business-delivery-summary.docx", OfficeImageExportFormat.Png)]
    [InlineData("word-business-delivery-summary.docx", OfficeImageExportFormat.Jpeg)]
    [InlineData("word-business-delivery-summary.docx", OfficeImageExportFormat.Svg)]
    [InlineData("native-word-report.docx", OfficeImageExportFormat.Png)]
    [InlineData("native-word-report.docx", OfficeImageExportFormat.Jpeg)]
    [InlineData("native-word-report.docx", OfficeImageExportFormat.Svg)]
    public void NativeFixturesUseExactlyThePdfPageScenes(string fixture, OfficeImageExportFormat format) {
        using WordDocument document = WordDocument.Load(Path.Combine(AppContext.BaseDirectory, "WordLayoutFixtures", fixture));
        var expected = document.ConvertToPdfWithEvidence().ToImages(new PdfImageExportOptions { Format = format, Scale = .25D });
        var actual = document.ToImages(new WordImageExportOptions { Format = format, Scale = .25D });
        Assert.Equal(expected.Count, actual.Count);
        for (int index = 0; index < actual.Count; index++) Assert.Equal(expected[index].Bytes, actual[index].Bytes);
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Svg)]
    public void WordImagesMatchPdfPagesIncludingStylesTablesAndOverflow(OfficeImageExportFormat format) {
        using WordDocument document = CreateDocument();
        var imageOptions = new WordImageExportOptions { Format = format, Scale = .5D };
        var expected = document.ConvertToPdfWithEvidence().ToImages(new PdfImageExportOptions { Format = format, Scale = .5D });
        var actual = document.ToImages(imageOptions);
        Assert.True(actual.Count > 1);
        Assert.Equal(expected.Count, actual.Count);
        for (int index = 0; index < actual.Count; index++) {
            Assert.Equal(expected[index].Width, actual[index].Width);
            Assert.Equal(expected[index].Height, actual[index].Height);
            Assert.Equal(expected[index].Bytes, actual[index].Bytes);
        }
        using var pdf = new MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var read = PdfReadDocument.Open(pdf);
        var snapshots = document.CreateVisualSnapshots();
        Assert.Equal(read.Pages.Count, document.GetEstimatedPageCount());
        for (int index = 0; index < snapshots.Count; index++) {
            Assert.Equal(read.Pages[index].GetTextSpans(includeArtifactText: true).Select(Geometry), snapshots[index].TextSpans.Select(Geometry));
            Assert.DoesNotContain(snapshots[index].TextSpans, span => span.Text.Contains('…'));
        }
        string text = string.Join("", snapshots.SelectMany(page => page.TextSpans).Select(span => span.Text));
        Assert.Contains("END_OF_LONG_PARAGRAPH", text);
        Assert.Contains("END_OF_TABLE_CELL", text);
        Assert.Contains(snapshots[0].TextSpans, span => span.FontSize > 18D && span.IsBold);
        if (format == OfficeImageExportFormat.Svg)
            Assert.Contains("#FF0000", System.Text.Encoding.UTF8.GetString(actual.SelectMany(page => page.Bytes).ToArray()), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void WordImageSelectionAndWrappersUseTheSamePages() {
        using WordDocument document = CreateDocument();
        var options = new WordImageExportOptions { PageSelector = OfficePageSelector.Parse("2"), Scale = .3D };
        var page = Assert.Single(document.ToImages(options));
        Assert.Equal(page.Bytes, document.ToImage(options).Bytes);
        AssertWordIdentity(document.ToImage(options), 2, 0, 1);
        AssertWordIdentity(page, 2, 0, 1);
        var selected = document.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, PageSelector = OfficePageSelector.Parse("2-3") });
        Assert.Equal(2, selected.Count);
        for (int index = 0; index < selected.Count; index++) AssertWordIdentity(selected[index], index + 2, index, 2);
        Assert.Equal(1, Assert.Single(document.CreateVisualSnapshots(options)).PageIndex);
        Assert.Equal(1, document.CreateVisualSnapshot(options).PageIndex);
        var batchOptions = new WordImageExportOptions {
            Format = OfficeImageExportFormat.Svg, Scale = .3D, PageSelector = OfficePageSelector.Parse("3,1,3"), MaxOutputs = 3
        };
        var ordered = document.ToImages(batchOptions);
        var expected = document.ConvertToPdfWithEvidence().ToImages(new PdfImageExportOptions {
            Format = OfficeImageExportFormat.Svg, Scale = .3D, PageSelector = OfficePageSelector.Parse("3,1,3")
        });
        Assert.Equal(expected.Select(image => image.Bytes), ordered.Select(image => image.Bytes), ByteArrayComparer.Instance);
        for (int index = 0; index < ordered.Count; index++)
            AssertWordIdentity(ordered[index], new[] { 3, 1, 3 }[index], index, 3);
        Assert.Equal(new[] { 2, 0, 2 }, document.CreateVisualSnapshots(batchOptions).Select(snapshot => snapshot.PageIndex));
        // A single image or snapshot needs a selector that names exactly one page.
        Assert.Throws<ArgumentException>(() => document.ToImage(batchOptions));
        Assert.Throws<ArgumentException>(() => document.CreateVisualSnapshot(batchOptions));
        batchOptions.MaxOutputs = 2;
        Assert.Throws<OfficeImageExportBatchLimitException>(() => document.ToImages(batchOptions));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ToImage(new WordImageExportOptions { PageSelector = OfficePageSelector.Parse("999") }).Bytes);
    }

    [Fact]
    public async Task WordBatchesRenderInParallelAndAsyncInPageOrder() {
        using WordDocument document = CreateDocument();
        var sequential = document.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = .3D });
        var parallel = document.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = .3D, MaxDegreeOfParallelism = 4 });
        var asynchronous = await document.ToImagesAsync(new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = .3D, MaxDegreeOfParallelism = 2 });
        Assert.True(sequential.Count > 2);
        Assert.Equal(sequential.Select(image => image.Bytes), parallel.Select(image => image.Bytes), ByteArrayComparer.Instance);
        Assert.Equal(sequential.Select(image => image.Bytes), asynchronous.Select(image => image.Bytes), ByteArrayComparer.Instance);
        Assert.Equal(sequential.Select(image => image.Name), asynchronous.Select(image => image.Name));
        Assert.Equal((await document.ToImageAsync(new WordImageExportOptions { PageSelector = OfficePageSelector.Parse("2") })).Bytes,
            document.ToImage(new WordImageExportOptions { PageSelector = OfficePageSelector.Parse("2") }).Bytes);
    }

    [Fact]
    public async Task WordConsumersReceiveTheBatchPagesInOrder() {
        using WordDocument document = CreateDocument();
        var options = new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, Scale = .3D, MaxDegreeOfParallelism = 2 };
        var batch = document.ToImages(options);
        var streamed = new List<OfficeImageExportResult>();
        document.ToImages(streamed.Add, options);
        var streamedAsync = new List<OfficeImageExportResult>();
        await document.ToImagesAsync((image, _) => { streamedAsync.Add(image); return Task.CompletedTask; }, options);
        Assert.Equal(batch.Select(image => image.Bytes), streamed.Select(image => image.Bytes), ByteArrayComparer.Instance);
        Assert.Equal(batch.Select(image => image.Bytes), streamedAsync.Select(image => image.Bytes), ByteArrayComparer.Instance);
    }

    [Fact]
    public void LayoutOptionsCannotCarryTheImageOptionsLossOrChartSettings() {
        using WordDocument document = CreateDocument();
        Assert.Throws<ArgumentException>(() => document.ToImage(new WordImageExportOptions { LayoutOptions = new WordPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail } }));
        var charts = new WordPdfExportOptions();
        charts.ChartRendering.Fidelity = OfficeChartFidelity.BestEffort;
        Assert.Throws<ArgumentException>(() => document.ToImage(new WordImageExportOptions { LayoutOptions = charts }));
        Assert.Throws<ArgumentNullException>(() => new WordImageExportOptions { LayoutOptions = null! });
    }

    [Fact]
    public void SharedLayoutHonorsConversionSettingsAndClonesThem() {
        using WordDocument document = CreateDocument();
        var options = new WordImageExportOptions {
            LayoutOptions = new WordPdfExportOptions { PageSize = new OfficeIMO.Pdf.PdfPageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(500)), PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() } }
        };
        WordImageExportOptions clone = options.Clone();
        options.LayoutOptions.PageSize = new OfficeIMO.Pdf.PdfPageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(800));
        var expected = document.ConvertToPdfWithEvidence(clone.LayoutOptions).ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg });
        clone.Format = OfficeImageExportFormat.Svg;
        var actual = document.ToImages(clone);
        Assert.Equal(expected.Select(page => page.Bytes), actual.Select(page => page.Bytes), ByteArrayComparer.Instance);
        Assert.Equal(400D, document.CreateVisualSnapshot(clone).Width);
    }

    [Fact]
    public void SharedConversionReportsOmissionsAndStrictImagesRejectThem() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Visible text before the unsupported chart.");
        var chart = document.AddChart(OfficeChartType.Pie,new OfficeChartData(new[] { "A" },
            new[] { new OfficeSeries("Values", new[] { 1D }) }));
        WordChartXml.Edit(document, chart, space => space.RemoveAllChildren());
        var conversion = document.ConvertToPdfWithEvidence();
        Assert.Contains(conversion.Warnings, warning => warning.Code == "native-body-chart-unsupported"
            && warning.LossKind == OfficeConversionLossKind.Omission);
        var options = new WordImageExportOptions { Policy = new OfficeImageExportPolicy { RequireNoOmissions = true } };
        Assert.Throws<OfficeImageExportPolicyException>(() => document.ToImage(options));
        Assert.Throws<OfficeImageExportPolicyException>(() => conversion.ToImages(new PdfImageExportOptions { Policy = options.Policy }));
    }

    [Fact]
    public void SharedLayoutRetainsCancellationTimeoutAndBatchBudgets() {
        using WordDocument document = CreateDocument();
        Assert.Throws<OperationCanceledException>(() => document.ToImage(cancellationToken: new CancellationToken(true)));
        Assert.Throws<OfficeImageExportTimeoutException>(() => document.ToImage(
            new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, RenderTimeout = TimeSpan.FromTicks(1) }));
        Assert.Throws<OfficeImageExportBatchLimitException>(() => document.ToImages(new WordImageExportOptions { MaxOutputs = 1 }));
        Assert.Throws<OfficeImageExportBatchLimitException>(() => document.ToImage(new WordImageExportOptions { MaxOutputBytes = 8 }));
        Assert.Throws<OperationCanceledException>(() => document.CreateVisualSnapshots(null, new CancellationToken(true)));
    }

    private static string Geometry(PdfTextSpan span) =>
        $"{span.Text}|{span.X:R}|{span.Y:R}|{span.Advance:R}|{span.FontSize:R}|{span.BaseFont}";

    private static void AssertWordIdentity(OfficeImageExportResult result, int pageNumber, int sequenceIndex, int sequenceCount) {
        Assert.Equal("Page " + pageNumber, result.Name);
        Assert.Equal("Word document", result.Source);
        Assert.Equal(sequenceIndex, result.SequenceIndex);
        Assert.Equal(sequenceCount, result.SequenceCount);
    }

    private static WordDocument CreateDocument() {
        WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => styles.Append(new Style(
            new StyleName { Val = "Shared heading" },
            new StyleRunProperties(new FontSize { Val = "41" }, new Bold())) {
                Type = StyleValues.Paragraph, StyleId = "SharedHeading"
            }));
        document.AddParagraph("Shared heading").StyleId("SharedHeading");
        document.AddParagraph(string.Join(" ", Enumerable.Repeat("Full paragraph wraps onto the following page.", 160)) + " END_OF_LONG_PARAGRAPH");
        WordTable table = document.AddTable(2, 1);
        table.Rows[0].Cells[0].Paragraphs[0].Text = string.Join(" ", Enumerable.Repeat("A table cell wraps completely.", 100)) + " END_OF_TABLE_CELL";
        table.Edit(tableXml => tableXml.TableProperties!.TableBorders = new TableBorders(new TopBorder { Val = BorderValues.Single, Color = "FF0000", Size = 16 }));
        document.AddPageBreak();
        document.AddParagraph("Final page");
        return document;
    }

    private sealed class ByteArrayComparer : System.Collections.Generic.IEqualityComparer<byte[]> {
        internal static ByteArrayComparer Instance { get; } = new();
        public bool Equals(byte[]? left, byte[]? right) => left != null && right != null && left.SequenceEqual(right);
        public int GetHashCode(byte[] value) => value.Length;
    }
}
