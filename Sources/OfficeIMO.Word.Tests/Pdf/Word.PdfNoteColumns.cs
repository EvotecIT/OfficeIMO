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

    [Fact]
    public void ANoteAfterTextColumnsWithoutNotesHasTheWidthOfItsOwnSection() {
        using WordDocument source = WordDocument.Create();
        source.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;
        source.Sections[0].ColumnCount = 2;
        source.AddParagraph("LEFTTEXT");
        source.AddParagraph().AddBreak(WordBreakType.Column);
        source.AddParagraph("RIGHTTEXT");
        WordSection section = source.AddSection(WordSectionBreakType.Continuous);
        section.ColumnCount = 1;
        section.AddParagraph("TEXT").AddFootnote(string.Join(" ", Enumerable.Repeat("continued note text", 7)) + " NOTEEND");

        using PdfPigDocument pdf = Convert(source, out string[] warnings);
        Assert.DoesNotContain(PlacementWarning, warnings);
        PdfPigPage page = Assert.Single(pdf.GetPages());
        // Two lines over the whole width. In the columns before, the end would stand on the right.
        Assert.True(Find(page, "NOTEEND").Left < page.Width / 2D);
    }

    [Fact]
    public void TheSeparatorOfAContinuedNoteFollowsTheMarginsOfItsPage() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("TEXT").AddFootnote(string.Join(" ", Enumerable.Repeat("continued note text", 900)) + " NOTEEND");
        WordSection narrow = source.AddSection(WordSectionBreakType.Continuous);
        for (int index = 0; index < 60; index++) narrow.AddParagraph("NEXT");

        using WordDocument columns = Reload(source, "word/document.xml", document => {
            int margin = 720;
            foreach (XElement properties in document.Descendants(Ns + "sectPr")) {
                properties.Add(new XElement(Ns15 + "footnoteColumns", new XAttribute(Ns + "val", 2)));
                foreach (string side in new[] { "left", "right" }) properties.Element(Ns + "pgMar")!.SetAttributeValue(Ns + side, margin);
                margin = 2880;
            }
        });
        object?[] separators = Array.Empty<object?>();
        using WordDocument text = Reload(columns, "word/footnotes.xml", notes => {
            // The layout of Word 2013 uses the ordinary separator on the following pages too.
            XElement[] special = notes.Descendants(Ns + "footnote").Where(note => note.Attribute(Ns + "type") != null).ToArray();
            special.Single(note => (string?)note.Attribute(Ns + "type") == "separator").Descendants(Ns + "p").Single()
                .Add(new XElement(Ns + "r", new XElement(Ns + "t", string.Join(" ", Enumerable.Repeat("CONTINUED", 7)))));
            separators = special.Select(note => (object?)new XElement(Ns + "footnote", new XAttribute(Ns + "id", (string)note.Attribute(Ns + "id")!))).ToArray();
        });
        using PdfPigDocument pdf = Convert(Reload(text, "word/settings.xml", settings => {
            settings.Root!.Elements(Ns + "footnotePr").Remove();
            settings.Root!.Element(Ns + "compat")!.AddBeforeSelf(new XElement(Ns + "footnotePr", separators));
        }), out string[] warnings);
        Assert.DoesNotContain(PlacementWarning, warnings);
        PdfPigPage page = pdf.GetPage(2);
        var words = page.GetWords().Where(word => word.Text.Contains("CONTINUED")).ToArray();
        Assert.Equal(7, words.Length);
        Assert.All(words, word => Assert.InRange(word.BoundingBox.Right, 144D, page.Width - 143D));
    }

    [Theory]
    [InlineData(1440, false)]
    [InlineData(3960, true)]
    public void TextColumnsWithoutNotesLimitANoteTableWithNoteColumnsOfItsOwnOnlyByTheirMargins(int margin, bool approximated) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].ColumnCount = 2;
        source.AddParagraph("TEXT");
        WordSection section = source.AddSection(WordSectionBreakType.Continuous);
        section.ColumnCount = 1;
        section.AddParagraph("TEXT").AddFootnote("NOTE");

        using WordDocument columns = Reload(source, "word/document.xml", document => {
            XElement[] sections = document.Descendants(Ns + "sectPr").ToArray();
            foreach (string side in new[] { "left", "right" }) sections[0].Element(Ns + "pgMar")!.SetAttributeValue(Ns + side, margin);
            sections[1].Add(new XElement(Ns15 + "footnoteColumns", new XAttribute(Ns + "val", 1)));
        });
        using PdfPigDocument pdf = Convert(Reload(columns, "word/footnotes.xml", notes => notes.Descendants(Ns + "p").Last().AddBeforeSelf(NoteTable(4000, 8000))), out string[] warnings);
        Assert.Equal(approximated, warnings.Contains(PlacementWarning));
        PdfPigPage page = Assert.Single(pdf.GetPages());
        Assert.True(Find(page, "ROW1B").Left - Find(page, "ROW1A").Left > 190D);
        Assert.True(Find(page, "ROW8A").Bottom < Find(page, "ROW1A").Bottom);
    }

    [Theory]
    [InlineData(1440, false)]
    [InlineData(3960, true)]
    public void NoteColumnsOfALaterSectionDivideTheMarginsOfTheSectionThatStartsThePage(int margin, bool approximated) {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("TEXT").AddFootnote("NOTE");
        source.AddPageBreak();
        WordSection section = source.AddSection(WordSectionBreakType.Continuous);
        section.AddParagraph("TEXT").AddFootnote("NOTE");

        using WordDocument columns = Reload(source, "word/document.xml", document => {
            XElement[] sections = document.Descendants(Ns + "sectPr").ToArray();
            foreach (string side in new[] { "left", "right" }) sections[0].Element(Ns + "pgMar")!.SetAttributeValue(Ns + side, margin);
            for (int index = 0; index < 2; index++) sections[index].Add(new XElement(Ns15 + "footnoteColumns", new XAttribute(Ns + "val", index + 1)));
        });
        using PdfPigDocument pdf = Convert(Reload(columns, "word/footnotes.xml", notes => notes.Descendants(Ns + "p").Last().AddBeforeSelf(NoteTable(1500, 3000))), out string[] warnings);
        Assert.Equal(approximated, warnings.Contains(PlacementWarning));
        Assert.Contains("ROW8A", string.Concat(pdf.GetPages().Select(page => page.Text)));
    }

    // The second section asks for two columns but has no note that could use them.
    [Fact]
    public void NoteColumnsOfASectionWithoutNotesDoNotLimitANoteTable() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("TEXT").AddFootnote("NOTE");
        source.AddSection(WordSectionBreakType.Continuous).AddParagraph("TEXT");

        using WordDocument columns = Reload(source, "word/document.xml", document => {
            XElement[] sections = document.Descendants(Ns + "sectPr").ToArray();
            foreach (string side in new[] { "left", "right" }) sections[0].Element(Ns + "pgMar")!.SetAttributeValue(Ns + side, 3960);
            for (int index = 0; index < 2; index++) sections[index].Add(new XElement(Ns15 + "footnoteColumns", new XAttribute(Ns + "val", index + 1)));
        });
        using PdfPigDocument pdf = Convert(Reload(columns, "word/footnotes.xml", notes => notes.Descendants(Ns + "p").Last().AddBeforeSelf(NoteTable(1500, 1500))), out string[] warnings);
        Assert.DoesNotContain(PlacementWarning, warnings);
        Assert.Contains("ROW8A", string.Concat(pdf.GetPages().Select(page => page.Text)));
    }

    [Fact]
    public void TextColumnsOfALaterSectionWithoutNotesDoNotLimitANoteTableWithNoteColumnsOfItsOwn() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("TEXT").AddFootnote("NOTE");
        WordSection section = source.AddSection(WordSectionBreakType.Continuous);
        section.ColumnCount = 2;
        section.AddParagraph("TEXT");

        using WordDocument columns = Reload(source, "word/document.xml", document => {
            foreach (XElement properties in document.Descendants(Ns + "sectPr")) properties.Add(new XElement(Ns15 + "footnoteColumns", new XAttribute(Ns + "val", 1)));
        });
        using PdfPigDocument pdf = Convert(Reload(columns, "word/footnotes.xml", notes => notes.Descendants(Ns + "p").Last().AddBeforeSelf(NoteTable(4000, 8000))), out string[] warnings);
        Assert.DoesNotContain(PlacementWarning, warnings);
        Assert.Contains("ROW8A", Assert.Single(pdf.GetPages()).Text);
    }

    [Fact]
    public void AnEarlierSectionOfAnotherPageSizeDoesNotLimitANoteTable() {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].ColumnCount = 4;
        source.AddParagraph("TEXT");
        WordSection section = source.AddSection(WordSectionBreakType.Continuous);
        section.ColumnCount = 1;
        section.AddParagraph("TEXT").AddFootnote("NOTE");

        using WordDocument wider = Reload(source, "word/document.xml", document => document.Descendants(Ns + "sectPr").First()
            .Element(Ns + "pgSz")!.SetAttributeValue(Ns + "w", 15000));
        using PdfPigDocument pdf = Convert(Reload(wider, "word/footnotes.xml", notes => notes.Descendants(Ns + "p").Last().AddBeforeSelf(NoteTable(4000, 8000))), out string[] warnings);
        Assert.DoesNotContain(PlacementWarning, warnings);
        Assert.Equal(2, pdf.NumberOfPages);
    }

    [Theory]
    [InlineData(2000, false, false)]
    [InlineData(4000, false, true)]
    [InlineData(2000, true, true)]
    public void ANoteTableGoesOnInTheNextColumnWhereItFits(int cellWidth, bool widerStyle, bool approximated) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].ColumnCount = 2;
        source.AddParagraph("TEXT").AddFootnote("NOTE");
        XElement table = NoteTable(cellWidth, widerStyle ? null : 2 * cellWidth);
        WordDocument styled = widerStyle ? Reload(source, "word/styles.xml", styles => styles.Root!.Add(new XElement(Ns + "style",
            new XAttribute(Ns + "type", "table"), new XAttribute(Ns + "styleId", "NoteTable"), new XElement(Ns + "name", new XAttribute(Ns + "val", "Note Table")),
            new XElement(Ns + "tblPr", new XElement(Ns + "tblW", new XAttribute(Ns + "w", 8000), new XAttribute(Ns + "type", "dxa")))))) : source;

        using PdfPigDocument pdf = Convert(Reload(styled, "word/footnotes.xml", notes => notes.Descendants(Ns + "p").Last().AddBeforeSelf(table)), out string[] warnings);
        Assert.Equal(approximated, warnings.Contains(PlacementWarning));
        PdfPigPage page = pdf.GetPage(1);
        var cells = page.GetWords().Where(word => word.Text.StartsWith("ROW", StringComparison.Ordinal)).ToArray();
        Assert.Equal(16, cells.Length);
        if (!approximated) Assert.Equal(4, cells.Select(word => Math.Round(word.BoundingBox.Left)).Distinct().Count());
    }

    /// <summary>Eight rows of two cells. Without a width of its own, the table takes that of its style.</summary>
    private static XElement NoteTable(int cellWidth, int? tableWidth) => new(Ns + "tbl",
        new XElement(Ns + "tblPr", tableWidth == null ? new XElement(Ns + "tblStyle", new XAttribute(Ns + "val", "NoteTable")) :
            new XElement(Ns + "tblW", new XAttribute(Ns + "w", tableWidth), new XAttribute(Ns + "type", "dxa")), new XElement(Ns + "tblLayout", new XAttribute(Ns + "type", "fixed"))),
        new XElement(Ns + "tblGrid", Enumerable.Range(0, 2).Select(_ => new XElement(Ns + "gridCol", new XAttribute(Ns + "w", cellWidth)))),
        Enumerable.Range(1, 8).Select(row => new XElement(Ns + "tr", new[] { "A", "B" }.Select(column => new XElement(Ns + "tc",
            new XElement(Ns + "tcPr", new XElement(Ns + "tcW", new XAttribute(Ns + "w", cellWidth), new XAttribute(Ns + "type", "dxa"))),
            new XElement(Ns + "p", new XElement(Ns + "r", new XElement(Ns + "t", "ROW" + row + column))))))));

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
