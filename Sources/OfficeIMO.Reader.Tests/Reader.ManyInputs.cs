using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader.Json;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Covers long jobs: no count limit by default, one bad file never ends the others, and finished results are kept.</summary>
public sealed class ReaderManyInputsTests : IDisposable {
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "reader-many-" + Guid.NewGuid().ToString("N"));

    public ReaderManyInputsTests() => Directory.CreateDirectory(_folder);
    public void Dispose() => Directory.Delete(_folder, true);

    [Fact]
    public async Task LargeBatchReadsEveryFileAndKeepsResultsAroundBrokenOnes() {
        string good = Write("good.txt", "good"), large = Write("large.txt", new string('x', 200)), nested = Write("nested.json", "[[[[1]]]]");
        string[] paths = Enumerable.Repeat(good, 600).ToArray();
        paths[300] = large; paths[301] = nested; paths[302] = Path.Combine(_folder, "missing.txt");
        OfficeDocumentReader reader = Reader();

        ReaderBatchReadException error = await Assert.ThrowsAsync<ReaderBatchReadException>(() =>
            reader.ReadDocumentsAsync(paths, new ReaderOptions { MaxInputBytes = 100 }));

        Assert.Equal(600, error.DocumentCount);
        Assert.Equal(paths, error.Outcomes.Select(outcome => outcome.Path));
        // The values of an over-nested file are not read, but its text is.
        Assert.Equal(new[] { 300, 302 }, error.Outcomes.Where(outcome => !outcome.Succeeded).Select(outcome => outcome.Index));
        Assert.Same(error.Outcomes[300].Error, error.InnerException);
        Assert.Equal(600, (await reader.ReadDocumentsAsync(Enumerable.Repeat(good, 600))).Count);
    }

    [Fact]
    public void FolderReadContinuesPastAnOversizedAndAnOverNestedFile() {
        foreach (string name in new[] { "a.txt", "d.txt" }) Write(name, "good");
        Write("b.txt", new string('x', 200)); Write("c.json", "[[[[1]]]]");

        ReaderIngestResult result = Reader().ReadFolderDetailed(_folder, options: new ReaderOptions { MaxInputBytes = 100 });

        Assert.Equal(new[] { true, false, true, true }, result.Files.Select(file => file.Parsed));
        Assert.All(result.Files.Where(file => !file.Parsed), file => Assert.NotEmpty(file.Warnings!));
    }

    [Fact]
    public async Task ABudgetForTheWholeBatchKeepsWhatWasReadBeforeItRanOut() {
        string path = Write("a.txt", "good");
        ReaderBatchReadException error = await Assert.ThrowsAsync<ReaderBatchReadException>(() => Reader().ReadDocumentsAsync(
            Enumerable.Repeat(path, 5), new ReaderOptions { ResourceLimits = new ReaderResourceLimits { MaxChunks = 2 } },
            new ReaderBatchOptions { MaxDegreeOfParallelism = 1 }));

        Assert.Equal(2, error.Outcomes.Count(outcome => outcome.Succeeded));
        Assert.Equal(5, error.DocumentCount);
        Assert.Equal("MaxChunks", Assert.IsType<OfficeLimitExceededException>(error.InnerException).LimitName);
    }

    [Fact]
    public async Task CancellingABatchIsNotReportedAsFailedDocuments() {
        string path = Write("a.txt", "good");
        using var cancellation = new CancellationTokenSource();
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddHandler(new ReaderHandlerRegistration {
            Id = "waiting", Extensions = new[] { ".txt" },
            ReadDocumentPathAsync = async (_, _, token) => { cancellation.Cancel(); await Task.Delay(Timeout.Infinite, token); return null!; }
        }).Build();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => reader.ReadDocumentsAsync(new[] { path, path }, cancellationToken: cancellation.Token));

        // A handler that gives up on its own has failed that document only.
        OfficeDocumentReader timingOut = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddHandler(new ReaderHandlerRegistration {
            Id = "timeout", Extensions = new[] { ".slow" }, ReadDocumentPath = (_, _, _) => throw new TaskCanceledException()
        }).Build();
        var outcomes = await timingOut.ReadOutcomesAsync(new[] { Write("b.slow", "x"), path });
        Assert.Equal(new[] { false, true }, outcomes.Select(outcome => outcome.Succeeded));
    }

    [Fact]
    public void ATraversalLimitIsCheckedBeforeTheFirstFileIsRead() {
        Write("a.txt", "good"); Directory.CreateDirectory(Path.Combine(_folder, "z"));
        for (int index = 0; index < 4; index++) Write("z/" + index + ".txt", "good");
        var options = new ReaderFolderOptions { MaxTraversalEntries = 4 };

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            Reader().EnumerateFolderDocuments(_folder, options).First());
        Assert.Equal("MaxTraversalEntries", error.LimitName);
        Assert.Throws<OfficeLimitExceededException>(() => Reader().EnumerateDocumentPaths(new[] { _folder }, options).First());
    }

    [Theory]
    [InlineData("word")]
    [InlineData("excel")]
    [InlineData("powerpoint")]
    public void PicturesOverTheLimitAreLeftOutAndTheTextIsKept(string format) {
        byte[] bytes = WithPictures(format, 3);
        string name = "source." + (format == "word" ? "docx" : format == "excel" ? "xlsx" : "pptx");

        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(bytes, name, new ReaderOptions { MaxOpenXmlImageAssets = 2 });
        Assert.Equal(2, result.Assets.Count);
        Assert.Contains(result.Chunks, chunk => chunk.Text!.Contains("Body text", StringComparison.Ordinal));
        OfficeDocumentDiagnostic warning = Assert.Single(result.Diagnostics, diagnostic => diagnostic.Category == OfficeDocumentDiagnosticCategory.Limit);
        Assert.Contains("MaxOpenXmlImageAssets (2)", warning.Message, StringComparison.Ordinal);

        OfficeDocumentReadResult sized = ReaderTestReaders.All.ReadDocument(bytes, name, new ReaderOptions { MaxOpenXmlImageTotalAssetBytes = Picture(0).Length });
        Assert.Equal(3, sized.Assets.Count);
        Assert.Single(sized.Assets, asset => asset.PayloadBytes != null);
        Assert.DoesNotContain(ReaderTestReaders.All.ReadDocument(bytes, name).Diagnostics,
            diagnostic => diagnostic.Category == OfficeDocumentDiagnosticCategory.Limit);
    }

    [Fact]
    public void AChartWithMissingValuesKeepsThePresentation() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide();
        slide.AddTextBox("Body text");
        slide.AddChart(new PowerPointChartData(new[] { "a", "b", "c" }, new[] {
            new PowerPointChartSeries("Values", new[] { 1D, 22D, 33D })
        }));
        using var stored = new MemoryStream();
        byte[] bytes = deck.ToBytes();
        stored.Write(bytes, 0, bytes.Length);
        using (PresentationDocument package = PresentationDocument.Open(stored, true)) {
            // A chart without a stored point is read as a value that is not a number.
            foreach (var point in package.PresentationPart!.SlideParts.Single().ChartParts.Single().ChartSpace!
                .Descendants<DocumentFormat.OpenXml.Drawing.Charts.NumericPoint>().Where(point => point.InnerText is "22" or "33").ToArray()) point.Remove();
        }

        OfficeDocumentReadResult result = ReaderTestReaders.All.ReadDocument(stored.ToArray(), "chart.pptx");

        Assert.Contains(result.Chunks, chunk => chunk.Text!.Contains("Body text", StringComparison.Ordinal));
        using JsonDocument chart = JsonDocument.Parse(Assert.Single(result.Visuals).Content);
        JsonElement values = chart.RootElement.GetProperty("series")[0].GetProperty("values");
        Assert.Equal(new[] { JsonValueKind.Number, JsonValueKind.Null, JsonValueKind.Null }, values.EnumerateArray().Select(value => value.ValueKind));
    }

    [Fact]
    public void ResultJsonAcceptsNumbersThatJsonCannotHold() {
        var result = new OfficeDocumentReadResult { Visuals = new[] { new ReaderVisual { Kind = "shape", X = double.NaN, Width = 2D } } };
        ReaderVisual visual = Assert.Single(OfficeDocumentReadResult.Parse(result.ToJson()).Visuals);
        Assert.Null(visual.X);
        Assert.Equal(2D, visual.Width);
    }

    [Fact]
    public void SafeIngestionStaysTightWhenTheOrdinaryDefaultsGrow() {
        ReaderOptions safe = ReaderOptions.CreateSafeIngestion();
        Assert.Equal(512, safe.MaxOpenXmlImageAssets);
        Assert.Equal(32L * 1024 * 1024, safe.MaxOpenXmlImageAssetBytes);
        Assert.Equal(128L * 1024 * 1024, safe.MaxOpenXmlImageTotalAssetBytes);
        Assert.Equal(10_000, safe.FolderOptions!.MaxFiles);
        Assert.Equal(10_000, safe.FolderOptions.MaxTraversalEntries);
    }

    private static OfficeDocumentReader Reader() => new OfficeDocumentReaderBuilder().AddPlainTextHandlers()
        .AddJsonHandler(new ReaderJsonOptions { MaxDepth = 3 }).Build();

    private string Write(string name, string text) {
        string path = Path.Combine(_folder, name);
        File.WriteAllText(path, text);
        return path;
    }

    private static byte[] Picture(int index) =>
        OfficeRasterImageEncoder.Encode(new OfficeRasterImage(1, index + 1, OfficeColor.Blue), OfficeImageExportFormat.Png);

    private static byte[] WithPictures(string format, int count) {
        byte[][] pictures = Enumerable.Range(0, count).Select(Picture).ToArray();
        if (format == "word") {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Body text");
            foreach (byte[] picture in pictures) {
                using var stream = new MemoryStream(picture);
                document.AddParagraph().AddImage(stream, OfficeLength.Pixels(1), OfficeLength.Pixels(1), new WordImageOptions { FileName = "pixel.png" });
            }
            return document.ToBytes();
        }
        if (format == "excel") {
            using ExcelDocument workbook = ExcelDocument.Create();
            ExcelSheet sheet = workbook.AddSheet("Data");
            sheet.Cell(1, 1).Value("Body text");
            for (int index = 0; index < count; index++)
                sheet.AddImage(index + 2, 1, pictures[index], new ExcelImageOptions { Width = OfficeLength.Pixels(1), Height = OfficeLength.Pixels(1) });
            return workbook.ToBytes();
        }
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide();
        slide.AddTextBox("Body text");
        foreach (byte[] picture in pictures) {
            using var stream = new MemoryStream(picture);
            slide.AddImage(stream);
        }
        return deck.ToBytes();
    }
}
