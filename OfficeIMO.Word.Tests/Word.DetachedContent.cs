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
