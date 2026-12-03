using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>
/// Paragraphs and tables built before they have a place in the document keep their content when they are attached, and
/// every wrapper handed out while they were detached edits the attached content.
/// </summary>
public partial class Word {
    private static readonly XNamespace DetachedW = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace DetachedWp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly byte[] DetachedPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEElEQVR4nGP4z8APRAwQCgAhVgQ5cqX/DQAAAABJRU5ErkJggg==");

    public static IEnumerable<object[]> DetachedParagraphRoutes() {
        foreach (string route in new[] { "body", "index", "after", "cell", "header", "headerCell" }) {
            yield return new object[] { route, false };
            yield return new object[] { route, true };
        }
    }

    [Theory]
    [MemberData(nameof(DetachedParagraphRoutes))]
    public void DetachedParagraphKeepsEveryWrapperAfterAttaching(string route, bool withoutDocument) {
        using var document = WordDocument.Create();
        var created = withoutDocument ? new WordParagraph() : new WordParagraph(document);
        WordParagraph added = created.AddText("Added");
        WordParagraph more = created.AddText(" more");
        created.ParagraphAlignment = WordParagraphAlignment.Center;

        WordParagraph attached = route switch {
            "body" => document.AddParagraph(created),
            "index" => InsertFirst(document, created),
            "after" => document.AddParagraph("Anchor").AddParagraph(created),
            "cell" => document.AddTable(1, 1).Rows[0].Cells[0].AddParagraph(created, removeExistingParagraphs: true),
            "header" => document.Sections[0].PageSetup.Header.AddParagraph("Anchor").AddParagraph(created),
            _ => document.Sections[0].PageSetup.Header.AddTable(1, 1).Rows[0].Cells[0].AddParagraph(created, removeExistingParagraphs: true),
        };
        Assert.Same(created, attached);
        added.Bold = true;
        more.Italic = true;
        created.AddText(" tail").Underline = WordUnderlineStyle.Single;
        Assert.Empty(document.OpenXmlSdkFallbacks);

        XElement paragraph = SavedStoryParagraphs(document.ToBytes(), route.StartsWith("header", StringComparison.Ordinal))
            .Single(p => DetachedText(p) == "Added more tail");
        XElement[] runs = paragraph.Elements(DetachedW + "r").Where(run => run.Element(DetachedW + "t") != null).ToArray();
        Assert.Equal(3, runs.Length);
        Assert.NotNull(runs[0].Element(DetachedW + "rPr")?.Element(DetachedW + "b"));
        Assert.Null(runs[0].Element(DetachedW + "rPr")?.Element(DetachedW + "i"));
        Assert.NotNull(runs[1].Element(DetachedW + "rPr")?.Element(DetachedW + "i"));
        Assert.NotNull(runs[2].Element(DetachedW + "rPr")?.Element(DetachedW + "u"));
        Assert.Equal("center", (string?)paragraph.Element(DetachedW + "pPr")?.Element(DetachedW + "jc")?.Attribute(DetachedW + "val"));
        Assert.Equal(route is "cell" or "headerCell", paragraph.Parent!.Name == DetachedW + "tc");

        static WordParagraph InsertFirst(WordDocument document, WordParagraph paragraph) {
            document.AddParagraph("Following");
            return document.InsertParagraphAt(0, paragraph);
        }
    }

    [Fact]
    public void DetachedTableKeepsCellContentAndDrawingIdsWhenInserted() {
        using var document = WordDocument.Create();
        WordParagraph anchor = document.AddParagraph("Anchor");
        WordTable table = document.CreateTable(2, 2);
        WordParagraph cellText = table.Rows[0].Cells[0].AddParagraph("Cell text", removeExistingParagraphs: true);
        table.Rows[0].Cells[1].Paragraphs[0].AddImage(new MemoryStream(DetachedPng), "cell.png");
        table.Rows[1].Cells[0].AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Nested";
        document.AddParagraph().AddImage(new MemoryStream(DetachedPng), "body.png");

        Assert.Same(table, document.InsertTableAfter(anchor, table));
        cellText.Bold = true;
        table.Rows[1].Cells[1].Paragraphs[0].Text = "After insertion";
        Assert.Empty(document.OpenXmlSdkFallbacks);

        byte[] saved = document.ToBytes();
        XElement savedTable = SavedStoryParagraphs(saved, header: false).First().Document!.Root!
            .Element(DetachedW + "body")!.Elements(DetachedW + "tbl").Single();
        Assert.Equal("Anchor", DetachedText(savedTable.ElementsBeforeSelf().Last()));
        XElement[] cells = savedTable.Elements(DetachedW + "tr").SelectMany(row => row.Elements(DetachedW + "tc")).ToArray();
        XElement boldRun = cells[0].Descendants(DetachedW + "r").Single();
        Assert.Equal("Cell text", DetachedText(boldRun));
        Assert.NotNull(boldRun.Element(DetachedW + "rPr")?.Element(DetachedW + "b"));
        Assert.Single(cells[1].Descendants(DetachedWp + "docPr"));
        Assert.Equal("Nested", DetachedText(cells[2].Element(DetachedW + "tbl")!));
        Assert.Equal("After insertion", DetachedText(cells[3]));
        string[] ids = SavedStoryParagraphs(saved, header: false).First().Document!.Descendants(DetachedWp + "docPr")
            .Select(docPr => (string)docPr.Attribute("id")!).ToArray();
        Assert.Equal(2, ids.Length);
        Assert.Equal(ids.Length, ids.Distinct().Count());
    }

    [Fact]
    public void DetachedTableInsertedInHeaderKeepsItsWrappers() {
        using var document = WordDocument.Create();
        WordParagraph anchor = document.Sections[0].PageSetup.Header.AddParagraph("Header anchor");
        WordTable table = document.CreateTable(1, 2);
        WordParagraph first = table.Rows[0].Cells[0].Paragraphs[0];
        first.Text = "First";
        table.Rows[0].Cells[1].AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Nested";

        document.InsertTableAfter(anchor, table);
        first.Italic = true;
        table.Rows[0].Cells[1].AddParagraph("Added after insertion");
        Assert.Empty(document.OpenXmlSdkFallbacks);

        XElement savedTable = SavedStoryParagraphs(document.ToBytes(), header: true).First().Document!.Root!
            .Elements(DetachedW + "tbl").Single();
        XElement[] cells = savedTable.Elements(DetachedW + "tr").Single().Elements(DetachedW + "tc").ToArray();
        Assert.NotNull(cells[0].Descendants(DetachedW + "r").Single().Element(DetachedW + "rPr")?.Element(DetachedW + "i"));
        Assert.Equal("NestedAdded after insertion", DetachedText(cells[1]));
    }

    [Fact]
    public void DetachedTableInsertedAfterAnotherTableKeepsItsContent() {
        using var document = WordDocument.Create();
        WordTable host = document.AddTable(1, 1);
        host.Rows[0].Cells[0].Paragraphs[0].Text = "Host";
        document.AddParagraph("After host");
        WordTable table = document.CreateTable(1, 1);
        WordParagraph cell = table.Rows[0].Cells[0].Paragraphs[0];
        cell.Text = "Inserted";

        Assert.Same(table, host.InsertTableAfterSelf(table));
        cell.Bold = true;
        Assert.Empty(document.OpenXmlSdkFallbacks);

        XElement body = SavedStoryParagraphs(document.ToBytes(), header: false).First().Document!.Root!.Element(DetachedW + "body")!;
        Assert.Equal(new[] { "Host", "Inserted", "After host" },
            body.Elements().Where(element => element.Name != DetachedW + "sectPr").Select(DetachedText));
        Assert.NotNull(body.Elements(DetachedW + "tbl").Last().Descendants(DetachedW + "b").SingleOrDefault());
    }

    private static IEnumerable<XElement> SavedStoryParagraphs(byte[] package, bool header) {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        ZipArchiveEntry entry = header
            ? zip.Entries.Single(e => e.FullName.StartsWith("word/header", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal))
            : zip.GetEntry("word/document.xml")!;
        using Stream stream = entry.Open();
        return XDocument.Load(stream).Descendants(DetachedW + "p").ToArray();
    }

    private static string DetachedText(XElement element) => string.Concat(element.Descendants(DetachedW + "t").Select(text => text.Value));
}
