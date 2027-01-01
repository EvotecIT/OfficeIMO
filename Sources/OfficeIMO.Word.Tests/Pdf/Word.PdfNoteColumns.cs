using System.Xml.Linq;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using PdfPigPage = UglyToad.PdfPig.Content.Page;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public sealed class WordPdfNoteColumnsTests {
    private const string PlacementWarning = "native-footnote-placement-approximated";

    [Fact]
    public void NotesInTheLayoutOfWord2010StayBelowTheColumnOfTheirReference() {
        using WordDocument source = WordDocument.Create();
        source.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
        source.Sections[0].ColumnCount = 2;
        source.AddParagraph("LEFTTEXT").AddFootnote("LEFTNOTE");
        source.AddParagraph().AddBreak(WordBreakType.Column);
        source.AddParagraph("RIGHTTEXT").AddFootnote("RIGHTNOTE " + string.Join(" ", Enumerable.Repeat("continued note text", 200)) + " NOTEEND");
        source.AddParagraph("AFTERLONG");
        source.AddSection(WordSectionBreakType.Continuous).AddParagraph("NEXTSECTION");

        using PdfPigDocument pdf = Convert(source, out string[] warnings);
        Assert.DoesNotContain(PlacementWarning, warnings);
        PdfPigPage first = pdf.GetPage(1);
        double middle = first.Width / 2D;
        Assert.True(Find(first, "LEFTNOTE").Left < middle);
        Assert.True(Find(first, "RIGHTNOTE").Left > middle);
        // Each column has a line of its own.
        Assert.Equal(new[] { true, false }, Rules(first).Select(rule => rule.Left < middle).OrderByDescending(left => left));
        // The long note goes on in the first column of the next page, and the next section waits for a page without notes.
        Assert.True(Find(pdf.GetPage(2), "NOTEEND").Left < middle);
        Assert.DoesNotContain("NEXTSECTION", pdf.GetPage(1).Text + pdf.GetPage(2).Text);
        Assert.Equal(3, pdf.NumberOfPages);
        Assert.Contains("NEXTSECTION", pdf.GetPage(3).Text);
    }

    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 1, 3)]
    [InlineData(WordCompatibilityMode.Word2013, 2, 3)]
    [InlineData(WordCompatibilityMode.Word2010, 1, 1)]
    public void NotesFillTheNumberOfColumnsTheirSectionAsksFor(WordCompatibilityMode mode, int textColumns, int expected) {
        using WordDocument source = WordDocument.Create();
        source.CompatibilitySettings.CompatibilityMode = mode;
        source.Sections[0].ColumnCount = textColumns;
        for (int index = 1; index <= 3; index++) source.AddParagraph("TEXT").AddFootnote("NOTE" + index + " with the same words");

        using PdfPigDocument pdf = Convert(Reload(source, "word/document.xml", document => document.Descendants(Ns + "sectPr").Last()
            .Add(new XElement(Ns15 + "footnoteColumns", new XAttribute(Ns + "val", 3)))), out string[] warnings);
        Assert.DoesNotContain(PlacementWarning, warnings);
        PdfPigPage page = pdf.GetPage(1);
        Assert.Equal(expected, Enumerable.Range(1, 3).Select(index => Math.Round(Find(page, "NOTE" + index).Left)).Distinct().Count());
        Assert.Single(Rules(page));
    }

    [Theory]
    [InlineData(2000, false)]
    [InlineData(4000, true)]
    public void ANoteTableGoesOnInTheNextColumnWhereItFits(int cellWidth, bool approximated) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].ColumnCount = 2;
        source.AddParagraph("TEXT").AddFootnote("NOTE");
        XElement table = new(Ns + "tbl",
            new XElement(Ns + "tblPr", new XElement(Ns + "tblW", new XAttribute(Ns + "w", 2 * cellWidth), new XAttribute(Ns + "type", "dxa")), new XElement(Ns + "tblLayout", new XAttribute(Ns + "type", "fixed"))),
            new XElement(Ns + "tblGrid", Enumerable.Range(0, 2).Select(_ => new XElement(Ns + "gridCol", new XAttribute(Ns + "w", cellWidth)))),
            Enumerable.Range(1, 8).Select(row => new XElement(Ns + "tr", new[] { "A", "B" }.Select(column => new XElement(Ns + "tc",
                new XElement(Ns + "tcPr", new XElement(Ns + "tcW", new XAttribute(Ns + "w", cellWidth), new XAttribute(Ns + "type", "dxa"))),
                new XElement(Ns + "p", new XElement(Ns + "r", new XElement(Ns + "t", "ROW" + row + column))))))));

        using PdfPigDocument pdf = Convert(Reload(source, "word/footnotes.xml", notes => notes.Descendants(Ns + "p").Last().AddBeforeSelf(table)), out string[] warnings);
        Assert.Equal(approximated, warnings.Contains(PlacementWarning));
        PdfPigPage page = pdf.GetPage(1);
        var cells = page.GetWords().Where(word => word.Text.StartsWith("ROW", StringComparison.Ordinal)).ToArray();
        Assert.Equal(16, cells.Length);
        if (!approximated) Assert.Equal(4, cells.Select(word => Math.Round(word.BoundingBox.Left)).Distinct().Count());
    }

    private static readonly XNamespace Ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Ns15 = "http://schemas.microsoft.com/office/word/2012/wordml";

    private static WordDocument Reload(WordDocument source, string part, Action<XDocument> edit) {
        using var stream = new MemoryStream();
        source.Save(stream);
        using (var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = archive.GetEntry(part)!;
            XDocument xml;
            using (Stream input = entry.Open()) xml = XDocument.Load(input);
            edit(xml);
            entry.Delete();
            using Stream output = archive.CreateEntry(part).Open();
            xml.Save(output);
        }
        return WordDocument.Load(new MemoryStream(stream.ToArray()));
    }

    private static UglyToad.PdfPig.Core.PdfRectangle Find(PdfPigPage page, string text) =>
        page.GetWords().Single(word => word.Text.Contains(text)).BoundingBox;

    private static UglyToad.PdfPig.Core.PdfRectangle[] Rules(PdfPigPage page) => page.Paths.Where(path => path.IsFilled)
        .Select(path => path.GetBoundingRectangle()).OfType<UglyToad.PdfPig.Core.PdfRectangle>().Where(rule => rule.Height < 2D && rule.Width > 100D).ToArray();

    private static PdfPigDocument Convert(WordDocument source, out string[] warnings) {
        var result = source.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = { FontFamily = "Arial" } });
        warnings = result.Warnings.Select(warning => warning.Code).ToArray();
        return PdfPigDocument.Open(result.ToBytes());
    }
}
