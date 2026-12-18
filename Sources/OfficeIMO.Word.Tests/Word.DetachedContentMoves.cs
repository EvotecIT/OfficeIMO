using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>
/// Content attached in another tree than the one it was built in keeps what it refers to and what the destination
/// document knows about it.
/// </summary>
public partial class Word {
    private static readonly XNamespace MovedR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace MovedPackageRels = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace MovedC = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    [Fact]
    public void AddTableAfterMovesATableCreatedInAnotherDocument() {
        using var document = WordDocument.Create();
        using var other = WordDocument.Create();
        WordParagraph anchor = other.AddParagraph("Other anchor");
        WordTable table = document.CreateTable(1, 1);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Moved cell";

        anchor.AddTableAfter(table);

        Assert.Empty(document.Tables);
        Assert.Equal("Moved cell", Assert.Single(other.Tables).Rows[0].Cells[0].Paragraphs[0].Text);
        Assert.Throws<InvalidOperationException>(() => other.AddParagraph("Second anchor").AddTableAfter(table));
        using var saved = new MemoryStream();
        other.Save(saved);
        using WordDocument reloaded = WordDocument.Load(new MemoryStream(saved.ToArray()));
        Assert.Equal("Moved cell", Assert.Single(reloaded.Tables).Rows[0].Cells[0].Paragraphs[0].Text);
    }

    [Fact]
    public void TableOfContentsFieldInAttachedStandaloneParagraphIsFound() {
        using var document = WordDocument.Create();
        document.AddParagraph("Body");
        Assert.Null(document.TableOfContents);

        var paragraph = new WordParagraph();
        paragraph.AddField(WordFieldType.TOC);
        document.AddParagraph(paragraph);

        Assert.NotNull(document.TableOfContents);
    }

    [Fact]
    public void TableInsertedInHeaderKeepsRebuildingItsGridFromCellWidths() {
        using var document = WordDocument.Create();
        WordParagraph anchor = document.Sections[0].PageSetup.Header.AddParagraph("Header anchor");
        WordTable table = document.CreateTable(1, 2);
        WordTable nested = table.Rows[0].Cells[0].AddTable(1, 2);

        anchor.AddTableAfter(table);
        table.Rows[0].Cells[0].Width = WordTableWidth.Length(OfficeIMO.OfficeLength.Emus(4000L * 635));
        table.Rows[0].Cells[1].Width = WordTableWidth.Length(OfficeIMO.OfficeLength.Emus(1000L * 635));
        nested.Rows[0].Cells[0].Width = WordTableWidth.Length(OfficeIMO.OfficeLength.Emus(3000L * 635));
        nested.Rows[0].Cells[1].Width = WordTableWidth.Length(OfficeIMO.OfficeLength.Emus(500L * 635));

        XElement savedTable = SavedStoryParagraphs(document.ToBytes(), header: true).First().Document!.Root!
            .Elements(DetachedW + "tbl").Single();
        Assert.Equal(new[] { 4000, 1000 }, GridColumns(savedTable));
        Assert.Equal(new[] { 3000, 500 }, GridColumns(savedTable.Descendants(DetachedW + "tbl").Single()));

        static int[] GridColumns(XElement table) => table.Element(DetachedW + "tblGrid")!.Elements(DetachedW + "gridCol")
            .Select(column => (int)column.Attribute(DetachedW + "w")!).ToArray();
    }

    [Fact]
    public void AttachedStandaloneParagraphDoesNotKeepItsSourcePackageAlive() {
        using var document = WordDocument.Create();
        WeakReference source = AttachStandaloneParagraph(document);
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        Assert.False(source.IsAlive);
        Assert.Equal("Standalone", document.Paragraphs.Last().Text);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static WeakReference AttachStandaloneParagraph(WordDocument document) {
        var paragraph = new WordParagraph();
        paragraph.AddText("Standalone");
        var source = new WeakReference(paragraph._ownedTree!);
        document.AddParagraph(paragraph);
        return source;
    }

    [Fact]
    public void HyperlinkInStandaloneParagraphResolvesAfterAttaching() {
        using var document = WordDocument.Create();
        var paragraph = new WordParagraph();
        paragraph.AddHyperlink("Site", new Uri("https://example.com/standalone"));
        document.AddParagraph(paragraph);

        AssertSavedHyperlinkTarget(document.ToBytes(), header: false, "https://example.com/standalone");
        Assert.Equal(new Uri("https://example.com/standalone"), document.Paragraphs.Last().Hyperlink!.Uri);
    }

    [Fact]
    public void HyperlinkInBodyParagraphAddedToHeaderResolvesThere() {
        using var document = WordDocument.Create();
        var paragraph = new WordParagraph(document);
        paragraph.AddHyperlink("Site", new Uri("https://example.com/header"));
        document.Sections[0].PageSetup.Header.AddParagraph("Header anchor").AddParagraph(paragraph);

        AssertSavedHyperlinkTarget(document.ToBytes(), header: true, "https://example.com/header");
    }

    [Fact]
    public void HyperlinkKeepsItsIdWhenAttachedInTheSamePart() {
        using var document = WordDocument.Create();
        var paragraph = new WordParagraph(document);
        WordHyperlink link = paragraph.AddHyperlink("Site", new Uri("https://example.com/same"));
        string? id = link.Id;
        document.AddParagraph(paragraph);

        Assert.Equal(id, document.Paragraphs.Last().Hyperlink!.Id);
        AssertSavedHyperlinkTarget(document.ToBytes(), header: false, "https://example.com/same");
    }

    [Fact]
    public void ImageInStandaloneParagraphResolvesAfterAttaching() {
        using var document = WordDocument.Create();
        var paragraph = new WordParagraph();
        paragraph.AddImage(new MemoryStream(DetachedPng), null, null, new OfficeIMO.Word.WordImageOptions { FileName = "standalone.png" });
        document.AddParagraph(paragraph);

        using var zip = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        XDocument xml = XDocument.Load(zip.GetEntry("word/document.xml")!.Open());
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        string id = (string)xml.Descendants(a + "blip").Single().Attribute(MovedR + "embed")!;
        XDocument rels = XDocument.Load(zip.GetEntry("word/_rels/document.xml.rels")!.Open());
        string target = (string)rels.Root!.Elements(MovedPackageRels + "Relationship").Single(r => (string?)r.Attribute("Id") == id).Attribute("Target")!;
        Assert.NotNull(zip.GetEntry("word/" + target.TrimStart('/')) ?? zip.GetEntry(target.TrimStart('/')));
    }

    private static void AssertSavedHyperlinkTarget(byte[] package, bool header, string target) {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        ZipArchiveEntry story = header
            ? zip.Entries.Single(e => Regex.IsMatch(e.FullName, @"^word/header\d*\.xml$"))
            : zip.GetEntry("word/document.xml")!;
        XDocument xml = XDocument.Load(story.Open());
        string id = (string)xml.Descendants(DetachedW + "hyperlink").Single().Attribute(MovedR + "id")!;
        XDocument rels = XDocument.Load(zip.GetEntry("word/_rels/" + story.Name + ".rels")!.Open());
        XElement relationship = rels.Root!.Elements(MovedPackageRels + "Relationship").Single(r => (string?)r.Attribute("Id") == id);
        Assert.Equal(target, (string?)relationship.Attribute("Target"));
        Assert.Equal("External", (string?)relationship.Attribute("TargetMode"));
    }

    [Fact]
    public void ChartInTableInsertedInHeaderResolvesAndKeepsItsHandle() {
        using var document = WordDocument.Create();
        WordParagraph anchor = document.Sections[0].PageSetup.Header.AddParagraph("Header anchor");
        WordTable table = document.CreateTable(1, 1);
        WordChart chart = table.Rows[0].Cells[0].Paragraphs[0].AddChart(OfficeIMO.OfficeChartType.BarClustered,
            new OfficeIMO.OfficeChartData(new[] { "A", "B" }, new[] { new OfficeIMO.OfficeSeries("Series", new[] { 1D, 2D }) { Color = OfficeIMO.OfficeColor.Blue } }),
            new WordChartOptions { Title = "Chart" });

        anchor.AddTableAfter(table);
        chart.Size(OfficeIMO.OfficeLength.Emus(1_234_567), OfficeIMO.OfficeLength.Emus(765_432));

        byte[] saved = document.ToBytes();
        using var zip = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        ZipArchiveEntry header = zip.Entries.Single(e => Regex.IsMatch(e.FullName, @"^word/header\d*\.xml$"));
        XDocument headerXml = XDocument.Load(header.Open());
        XElement chartReference = headerXml.Descendants(MovedC + "chart").Single();
        string id = (string)chartReference.Attribute(MovedR + "id")!;
        XDocument rels = XDocument.Load(zip.GetEntry("word/_rels/" + header.Name + ".rels")!.Open());
        XElement relationship = rels.Root!.Elements(MovedPackageRels + "Relationship").Single(r => (string?)r.Attribute("Id") == id);
        Assert.EndsWith("/chart", (string)relationship.Attribute("Type")!, StringComparison.Ordinal);
        XElement extent = headerXml.Descendants(DetachedWp + "extent").Single();
        Assert.Equal("1234567", (string?)extent.Attribute("cx"));
    }

    [Fact]
    public void ChartInTableMovedFromAnotherDocumentBringsItsOwnPartsAndWorkbook() {
        using var source = WordDocument.Create();
        WordTable table = source.CreateTable(1, 1);
        table.Rows[0].Cells[0].Paragraphs[0].AddChart(OfficeChartType.ColumnClustered,
            new OfficeIMO.OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("MovedSeries", new[] { 1d, 2d }) }));
        using var destination = WordDocument.Create();
        destination.AddParagraph("Own").AddChart(OfficeChartType.ColumnClustered,
            new OfficeIMO.OfficeChartData(new[] { "C", "D" }, new[] { new OfficeSeries("OwnSeries", new[] { 3d, 4d }) }));

        destination.AddParagraph("Anchor").AddTableAfter(table);
        byte[] saved = destination.ToBytes();

        using (var reloaded = WordDocument.Load(new MemoryStream(saved))) {
            Assert.Equal(new[] { "OwnSeries", "MovedSeries" }, reloaded.Charts.Select(chart => {
                Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
                return Assert.Single(snapshot.Data.Series).Name;
            }).ToArray());
        }

        // Each chart reference names its own chart part, and the moved chart's part keeps its embedded workbook.
        using var zip = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        XDocument body = XDocument.Load(zip.GetEntry("word/document.xml")!.Open());
        XDocument rels = XDocument.Load(zip.GetEntry("word/_rels/document.xml.rels")!.Open());
        string[] chartParts = body.Descendants(MovedC + "chart")
            .Select(reference => (string)reference.Attribute(MovedR + "id")!)
            .Select(id => (string)rels.Root!.Elements(MovedPackageRels + "Relationship").Single(r => (string?)r.Attribute("Id") == id).Attribute("Target")!)
            .Select(target => new Uri(new Uri("http://package/word/document.xml"), target).AbsolutePath.TrimStart('/'))
            .ToArray();
        Assert.Equal(2, chartParts.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        string movedPart = chartParts[1];
        int slash = movedPart.LastIndexOf('/');
        ZipArchiveEntry? movedRels = zip.GetEntry(movedPart.Substring(0, slash) + "/_rels/" + movedPart.Substring(slash + 1) + ".rels");
        Assert.NotNull(movedRels);
        XElement workbook = Assert.Single(XDocument.Load(movedRels!.Open()).Root!.Elements(MovedPackageRels + "Relationship"),
            r => ((string?)r.Attribute("Type"))?.EndsWith("/package", StringComparison.Ordinal) == true);
        string workbookTarget = (string)workbook.Attribute("Target")!;
        string workbookPart = new Uri(new Uri("http://package/" + movedPart), workbookTarget).AbsolutePath.TrimStart('/');
        Assert.True(zip.GetEntry(workbookPart)?.Length > 0, workbookPart);
    }
}
