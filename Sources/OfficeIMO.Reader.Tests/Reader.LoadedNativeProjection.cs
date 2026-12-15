using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader.Excel;
using OfficeIMO.Reader.PowerPoint;
using OfficeIMO.Reader.Word;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderLoadedNativeProjectionTests {
    private static readonly byte[] Pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");

    [Theory]
    [InlineData("word", "officeimo.reader.word")]
    [InlineData("excel", "officeimo.reader.excel")]
    [InlineData("powerpoint", "officeimo.reader.powerpoint")]
    public void LoadedProjectionUsesCurrentModelAndPreservesPayloadOwner(string format, string capability) {
        using Fixture fixture = Create(format);
        OfficeDocumentReadResult full = fixture.Read(null, default);
        Assert.Contains(full.Chunks, chunk => chunk.Text!.Contains("Current model evidence", StringComparison.Ordinal));
        Assert.NotEmpty(full.Assets);
        Assert.False(string.IsNullOrEmpty(full.Markdown));
        Assert.Contains(capability, full.CapabilitiesUsed);

        // These load-admission settings do not retroactively constrain a caller-owned model.
        var options = new ReaderOptions {
            Projection = ReaderProjection.TextAndMetadata, MaxInputBytes = 0,
            OpenXmlMaxPartUncompressedBytes = 1, MaxOpenXmlImageAssetBytes = 1
        };
        OfficeDocumentReadResult lean = fixture.Read(options, default);
        Assert.Contains(lean.Chunks, chunk => chunk.Text!.Contains("Current model evidence", StringComparison.Ordinal));
        Assert.All(lean.Chunks, chunk => Assert.Null(chunk.Markdown));
        Assert.Null(lean.Markdown);
        Assert.Empty(lean.Assets);
        Assert.Empty(lean.Visuals);
        Assert.Contains("officeimo.reader.projection.text-and-metadata", lean.CapabilitiesUsed);
        Assert.Equal("archive!/current-model", lean.Source.Path);
        Assert.Null(lean.Source.SourceHash);
        Assert.Null(lean.Source.LengthBytes);
        Assert.All(lean.Chunks, chunk => Assert.Equal("archive!/current-model", chunk.Location.Path));

        using OfficeEmbeddedPayloadInspection payloads = fixture.Inspect();
        Assert.Single(payloads.Payloads);
        Stream detached = payloads.OpenRead(0);
        fixture.Dispose();
        using (detached) {
            Assert.False(detached.CanWrite);
            using var bytes = new MemoryStream(); detached.CopyTo(bytes);
            Assert.Equal(new byte[] { 1, 2, 3 }, bytes.ToArray());
        }
        Assert.Contains(lean.Chunks, chunk => chunk.Text!.Contains("Current model evidence", StringComparison.Ordinal));
        Assert.Equal(ReaderProjection.TextAndMetadata, options.Projection);
        Assert.Equal(0, options.MaxInputBytes);
    }

    [Theory]
    [InlineData("word")]
    [InlineData("excel")]
    [InlineData("powerpoint")]
    public void LoadedProjectionEnforcesOutputBudgetAndRestoresScopeAfterFailure(string format) {
        using Fixture fixture = Create(format);
        var options = new ReaderOptions {
            Projection = ReaderProjection.TextAndMetadata,
            ResourceLimits = new ReaderResourceLimits { MaxChunkCharacters = 1 }
        };
        OfficeLimitExceededException limit = Assert.Throws<OfficeLimitExceededException>(() => fixture.Read(options, default));
        Assert.Equal(nameof(ReaderResourceLimits.MaxChunkCharacters), limit.LimitName);
        Assert.Equal(1, limit.Limit);
        // A failed lean scope must not leak into a later default Full call.
        Assert.NotEmpty(fixture.Read(null, default).Assets);
        Assert.Equal(1, options.ResourceLimits.MaxChunkCharacters);
    }

    [Theory]
    [InlineData("word")]
    [InlineData("excel")]
    [InlineData("powerpoint")]
    public void LoadedProjectionCancellationAndInvalidOptionsLeaveOwnerUsable(string format) {
        using Fixture fixture = Create(format);
        using var canceled = new CancellationTokenSource(); canceled.Cancel();
        Assert.Throws<OperationCanceledException>(() => fixture.Read(null, canceled.Token));
        Assert.Throws<ArgumentOutOfRangeException>(() => fixture.Read(new ReaderOptions { Projection = (ReaderProjection)99 }, default));
        Assert.NotEmpty(fixture.Read(null, default).Chunks);
        using OfficeEmbeddedPayloadInspection payloads = fixture.Inspect();
        Assert.Single(payloads.Payloads);
    }

    [Fact]
    public void LoadedExcelProjectionSnapshotsOptionsBeforeCallerConverterRuns() {
        using ExcelDocument document = ExcelDocument.Create();
        var sheet = document.AddSheet("Evidence");
        sheet.Cell(1, 1).Value("Header"); sheet.Cell(2, 1).Formula("1+1"); sheet.Cell(3, 1).Value("Stable value");
        var options = new ReaderOptions { Projection = ReaderProjection.TextAndMetadata, ResourceLimits = new ReaderResourceLimits { MaxChunkCharacters = 1000 } };
        var format = new ReaderExcelOptions { SheetName = "Evidence", A1Range = "A1:A3", ChunkRows = 0, ReadOptions = new ExcelReaderOptions() };
        int calls = 0;
        format.ReadOptions.CellValueConverter = _ => {
            calls++;
            options.Projection = ReaderProjection.Full;
            options.ResourceLimits.MaxChunkCharacters = 0;
            format.A1Range = "Z1:Z2";
            format.ReadOptions.CellValueConverter = _ => throw new InvalidOperationException("Caller replacement must not replace the captured converter.");
            return ExcelCellValue.NotHandled;
        };
        OfficeDocumentReadResult result = document.ReadDocument("logical-sheet", options, format);
        Assert.True(calls > 1);
        Assert.Null(result.Markdown);
        Assert.Equal(new[] { "A1:A1", "A2:A2", "A3:A3" }, result.Chunks.Select(chunk => chunk.Location.A1Range));
        Assert.Equal("1", Assert.Single(result.Metadata, entry => entry.Id == "excel-formula-count").Value);
        Assert.Equal(0, format.ChunkRows);
        Assert.Equal("Z1:Z2", format.A1Range);
    }

    private static Fixture Create(string format) {
        if (format == "word") {
            WordDocument document;
            using (WordDocument created = WordDocument.Create()) {
                using var picture = new MemoryStream(Pixel, writable: false);
                created.AddParagraph("Current model evidence").AddImage(picture, OfficeIMO.OfficeLength.Pixels(1), OfficeIMO.OfficeLength.Pixels(1), new OfficeIMO.Word.WordImageOptions { FileName = "pixel.png" });
                document = WordPackageXml.EditSavedAndLoad(created, package => AddPayload(package.MainDocumentPart!));
            }
            return new Fixture(document, (options, token) => document.ReadDocument("archive!/current-model", options, cancellationToken: token), () => document.InspectEmbeddedPayloads());
        }
        if (format == "excel") {
            using var workbook = new MemoryStream();
            using (ExcelDocument created = ExcelDocument.Create()) {
                var sheet = created.AddSheet("Evidence");
                sheet.Cell(1, 1).Value("Header"); sheet.Cell(2, 1).Value("Current model evidence");
                sheet.AddImage(1, 1, Pixel, new OfficeIMO.Excel.ExcelImageOptions { Width = OfficeIMO.OfficeLength.Pixels(1), Height = OfficeIMO.OfficeLength.Pixels(1) });
                byte[] saved = created.ToBytes();
                workbook.Write(saved, 0, saved.Length);
            }
            workbook.Position = 0;
            using (var package = SpreadsheetDocument.Open(workbook, true))
                AddPayload(package.WorkbookPart!.WorksheetParts.Single());
            ExcelDocument document = ExcelDocument.Load(new MemoryStream(workbook.ToArray()));
            return new Fixture(document, (options, token) => document.ReadDocument("archive!/current-model", options, cancellationToken: token), () => document.InspectEmbeddedPayloads());
        }
        using var seed = PowerPointDocument.Create();
        seed.AddSlide();
        using var bytes = new MemoryStream();
        byte[] markup = seed.ToBytes();
        bytes.Write(markup, 0, markup.Length);
        bytes.Position = 0;
        using (var package = PresentationDocument.Open(bytes, true))
            AddPayload(package.PresentationPart!.SlideParts.Single());
        var presentation = PowerPointDocument.Load(new MemoryStream(bytes.ToArray()));
        var slide = presentation.Slides[0];
        slide.AddTextBox("Current model evidence", OfficeLength.Emus(100000), OfficeLength.Emus(100000),
            OfficeLength.Emus(2000000), OfficeLength.Emus(500000));
        using (var picture = new MemoryStream(Pixel, writable: false)) slide.AddImage(picture, OfficeImageFormat.Png);
        return new Fixture(presentation, (options, token) => presentation.ReadDocument("archive!/current-model", options, cancellationToken: token), () => presentation.InspectEmbeddedPayloads());
    }

    private static void AddPayload(OpenXmlPart owner) {
        EmbeddedPackagePart part = owner.AddNewPart<EmbeddedPackagePart>("application/octet-stream", "rPayload");
        using var bytes = new MemoryStream(new byte[] { 1, 2, 3 }, writable: false); part.FeedData(bytes);
    }

    private sealed class Fixture : IDisposable {
        private readonly IDisposable _owner;
        private bool _disposed;
        internal Fixture(IDisposable owner, Func<ReaderOptions?, CancellationToken, OfficeDocumentReadResult> read,
            Func<OfficeEmbeddedPayloadInspection> inspect) { _owner = owner; Read = read; Inspect = inspect; }
        internal Func<ReaderOptions?, CancellationToken, OfficeDocumentReadResult> Read { get; }
        internal Func<OfficeEmbeddedPayloadInspection> Inspect { get; }
        public void Dispose() { if (_disposed) return; _disposed = true; _owner.Dispose(); }
    }
}
