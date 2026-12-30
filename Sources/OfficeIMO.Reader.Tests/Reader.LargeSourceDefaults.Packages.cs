using System.Text;
using OfficeIMO.Core;
using OfficeIMO.Epub;
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Epub;
using OfficeIMO.Reader.OpenDocument;
using Xunit;
using static OfficeIMO.Shared.Tests.EpubIntegrityFixtures;

namespace OfficeIMO.Tests;

public sealed class ReaderLargePackageDefaultsTests {
    [Fact]
    public void OpenDocumentSheetWiderThan256Columns() {
        OdsDocument document = OdsDocument.Create();
        OdsSheet sheet = document.AddSheet("Wide");
        for (int row = 0; row < 20; row++)
            for (int column = 0; column < 400; column++) sheet.Cell(row, column).SetString($"r{row}c{column}");
        byte[] source = Save(document);

        ReaderTable table = Assert.Single(Read(source, "wide.ods", new ReaderOptions()).Chunks.SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()));
        Assert.Contains("r19c399", table.Rows.SelectMany(row => row));

        OfficeDocumentReadResult safe = Read(source, "wide.ods", ReaderOptions.CreateSafeIngestion());
        Assert.Contains(safe.Chunks.SelectMany(chunk => chunk.Warnings ?? Array.Empty<string>()), warning => warning.Contains("256 columns", StringComparison.Ordinal));
    }

    [Fact]
    public void OpenDocumentSheetKeepsItsColumnsAcrossALongBlankStretch() {
        OdsDocument document = OdsDocument.Create();
        OdsSheet sheet = document.AddSheet("Sparse");
        sheet.Cell(0, 0).SetString("First");
        sheet.Cell(0, 399).SetString("Header");
        sheet.Cell(1_000_000, 399).SetString("Far");

        ReaderTable table = Assert.Single(Read(Save(document), "sparse.ods", new ReaderOptions { MaxTableRows = int.MaxValue }).Chunks
            .SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()));

        Assert.Equal("Far", Assert.Single(table.Rows)[399]);
    }

    [Fact]
    public void OpenDocumentSheetKeepsItsColumnsWhenOnlyAFewOfItsRowsAreRead() {
        byte[] source = RepeatedRowSheet(rows: 100_000, columns: 400);

        ReaderTable table = Assert.Single(Read(source, "repeated.fods", new ReaderOptions { MaxTableRows = 10 }).Chunks
            .SelectMany(chunk => chunk.Tables ?? Array.Empty<ReaderTable>()));

        Assert.Equal(10, table.Rows.Count);
        Assert.All(table.Rows, row => Assert.Equal(400, row.Count));
    }

    [Fact]
    public void OpenDocumentTextWithManyLinks() {
        OdtDocument document = OdtDocument.Create();
        for (int index = 0; index < 5_000; index++) document.AddParagraph("See ").AddHyperlink("page " + index, "https://example.com/" + index);
        byte[] source = Save(document);

        Assert.Equal(5_000, Read(source, "links.odt", new ReaderOptions()).Links.Count);
        Assert.Throws<OfficeLimitExceededException>(() => Read(source, "links.odt", ReaderOptions.CreateSafeIngestion()));
    }

    [Fact]
    public void SmallOpenDocumentSheetThatRepeatsARowAMillionTimesIsRefused() {
        byte[] source = RepeatedRowSheet(rows: 1_000_000, columns: 16_000);
        var options = new ReaderOptions { MaxTableRows = int.MaxValue };

        Assert.Throws<OfficeLimitExceededException>(() => Read(source, "small.fods", options));
    }

    [Fact]
    public void EpubWithManyChaptersAndOneLongChapter() {
        const int chapters = 700;
        string longText = Xhtml(string.Concat(Enumerable.Range(0, 90_000).Select(index => "<p>Paragraph " + index + " of a long chapter about the sea</p>")));
        byte[] source = Package(
            Enumerable.Range(0, chapters).Select(index => ("c" + index, "c" + index + ".xhtml", "application/xhtml+xml", "")).ToArray(),
            string.Concat(Enumerable.Range(0, chapters).Select(index => "<itemref idref='c" + index + "'/>")),
            Enumerable.Range(0, chapters).Select(index => ("c" + index + ".xhtml", index == 1 ? longText : Xhtml("<p>Chapter " + index + "</p>"))).ToArray());

        OfficeDocumentReadResult result = Read(source, "book.epub", new ReaderOptions());

        Assert.Equal(chapters, result.Pages.Count);
        Assert.Contains(result.Chunks, chunk => chunk.Text.Contains("Paragraph 89999 ", StringComparison.Ordinal));
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Category == OfficeDocumentDiagnosticCategory.Limit);
        Assert.Contains(Read(source, "book.epub", ReaderOptions.CreateSafeIngestion()).Diagnostics, diagnostic => diagnostic.Category == OfficeDocumentDiagnosticCategory.Limit);
    }

    [Fact]
    public void SmallEpubThatRepeatsOneChapterStopsAtTheRepeatLimit() {
        byte[] source = Package(new[] { ("c", "c.xhtml", "application/xhtml+xml", "") },
            string.Concat(Enumerable.Repeat("<itemref idref='c'/>", 50_000)),
            new[] { ("c.xhtml", Xhtml("<p>" + new string('x', 2_000_000) + "</p>")) });

        OfficeDocumentReadResult result = Read(source, "book.epub", new ReaderOptions());

        Assert.InRange(result.Pages.Count, 1, 1_000);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "epub.chapter.size-limit");
    }

    [Fact]
    public void SafeIngestionKeepsTightEpubLimitsBesideOtherOptions() {
        byte[] source = Package(new[] { ("c", "c.xhtml", "application/xhtml+xml", "") },
            string.Concat(Enumerable.Repeat("<itemref idref='c'/>", 501)), new[] { ("c.xhtml", Xhtml("<p>Text</p>")) });

        Assert.Equal(500, Pages(new EpubLoadOptions { PreferSpineOrder = true }));
        Assert.Equal(501, Pages(new EpubLoadOptions { MaxChapters = 1_000 }));

        int Pages(EpubLoadOptions load) => new OfficeDocumentReaderBuilder().AddEpubHandler(new ReaderEpubOptions { LoadOptions = load }).Build()
            .ReadDocument(new MemoryStream(source), "book.epub", ReaderOptions.CreateSafeIngestion()).Pages.Count;
    }

    private static byte[] RepeatedRowSheet(int rows, int columns) => Encoding.UTF8.GetBytes(
        "<office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.4\" office:mimetype=\"application/vnd.oasis.opendocument.spreadsheet\">"
        + $"<office:body><office:spreadsheet><table:table table:name=\"S\"><table:table-column table:number-columns-repeated=\"{columns}\"/>"
        + $"<table:table-row table:number-rows-repeated=\"{rows}\"><table:table-cell table:number-columns-repeated=\"{columns}\" office:value-type=\"string\"><text:p>x</text:p></table:table-cell></table:table-row>"
        + "</table:table></office:spreadsheet></office:body></office:document>");

    private static byte[] Save(OdfDocument document) {
        using var stream = new MemoryStream();
        document.Save(stream);
        return stream.ToArray();
    }

    private static OfficeDocumentReadResult Read(byte[] source, string name, ReaderOptions options) =>
        new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().AddEpubHandler().Build().ReadDocument(new MemoryStream(source), name, options);
}
