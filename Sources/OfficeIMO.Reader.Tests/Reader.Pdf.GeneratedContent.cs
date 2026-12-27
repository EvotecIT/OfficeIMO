using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderPdfGeneratedContentTests {
    [Fact]
    public void DetectedTableKeepsItsGeometryAndCellsWithoutInventingSourceText() {
        byte[] pdf = PdfDocument.Create(builder => builder.Content(content => content.Table(new[] {
            new[] { "Code", "Name", "Qty" }, new[] { "A-100", "Alpha", "2" }, new[] { "B-200", "Beta", "14" }
        }, new PdfTableOptions { Style = new PdfTableStyle { HeaderRowCount = 1 } }))).ToBytes();
        using var stream = new MemoryStream(pdf, writable: false);
        var document = PdfReaderAdapter.ReadDocument(stream, "table.pdf");
        var block = Assert.Single(document.Pages.SelectMany(page => page.Blocks), block => block.Kind == "table");
        Assert.Empty(block.Text);
        Assert.False(string.IsNullOrWhiteSpace(block.Id));
        Assert.Equal(1, block.Location!.PageNumber);
        Assert.NotNull(block.Region);
        Assert.True(block.Region!.Width > 0 && block.Region.Height > 0);
        Assert.Contains(document.Pages.SelectMany(page => page.Tables).SelectMany(table => table.Rows), row => row.Contains("A-100") && row.Contains("Alpha"));
        Assert.DoesNotContain(document.EnumerateBlocks(), item => item.Text.Contains("A-100") || item.Text.Contains("B-200"));
        var logical = PdfDocument.Load(pdf).Read();
        Assert.Contains(logical.Pages.SelectMany(page => page.TextBlocks), item => item.IsTableContent && item.Text.Contains("A-100"));
    }

    [Theory]
    [MemberData(nameof(OfficeIMO.Tests.Pdf.PdfTurnedPageFixture.Pages), MemberType = typeof(OfficeIMO.Tests.Pdf.PdfTurnedPageFixture))]
    public void TableRegionsOnTurnedPagesSurroundTheTextOfTheTable(int rotation, string turn) {
        using var stream = new MemoryStream(OfficeIMO.Tests.Pdf.PdfTurnedPageFixture.Create(rotation, turn), writable: false);

        var blocks = PdfReaderAdapter.ReadDocument(stream, "turned.pdf").Pages.SelectMany(page => page.Blocks).ToArray();

        var region = Assert.Single(blocks, block => block.Kind == "table").Region!;
        // The table keeps its size, however the page is turned.
        Assert.Equal(224.45 * 60, region.Width * region.Height, 0);
        Assert.All(blocks.Where(block => block.Text.StartsWith("Sales", StringComparison.Ordinal)), block =>
            Assert.False(block.Region!.X >= region.X && block.Region.X <= region.X + region.Width &&
                block.Region.Y >= region.Y && block.Region.Y <= region.Y + region.Height));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void NonTextPdfChunksAreMarkedAsGeneratedContent(bool perPage, bool imageOnly) {
        byte[] png = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(20, 30, OfficeColor.White), OfficeImageExportFormat.Png);
        byte[] pdf = PdfDocument.Create(document => document.Page(page => {
            page.Size(global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(300));
            if (imageOnly) page.Canvas(canvas => canvas.Image(png, global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(200), global::OfficeIMO.OfficeLength.Points(300)));
        })).ToBytes();
        using var stream = new MemoryStream(pdf, writable: false);
        var chunks = PdfReaderAdapter.Read(stream, "empty.pdf", pdfOptions: new ReaderPdfOptions { ChunkByPage = perPage }).ToArray();
        Assert.NotEmpty(chunks);
        Assert.All(chunks, chunk => Assert.Contains(chunk.Location.SourceBlockKind, new[] { "warning", "visual" }));
        if (imageOnly) Assert.Contains(chunks, chunk => chunk.Visuals?.Count > 0);
    }
}
