using System.Text.RegularExpressions;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public sealed class WordPdfNoteLayoutTests {
    [Fact]
    public void FootnoteNumbersRestartOnThePagesOfThePdf() {
        using WordDocument source = WordDocument.Create();
        // Word 2013 and later ignore the start number here. Continuous letters that start at 0 have a blank first label.
        source.Sections[0].AddFootnoteProperties(WordNumberFormat.UpperLetter,
            WordFootnotePosition.PageBottom, WordNoteNumberRestart.EachPage, startNumber: 0);
        for (int index = 1; index <= 90; index++) {
            WordParagraph paragraph = source.AddParagraph($"[R{index}");
            if (index % 10 == 0) paragraph.AddFootnote($"[N{index}]");
        }

        ConvertNotes(source, out string[] pages, "native-note-page-restart-approximated", "native-footnote-placement-approximated", "footnote-numbers-unstable");
        Assert.True(pages.Length > 1);
        // Every note is printed once, with a label in front of it.
        Assert.Equal(new[] { "10", "20", "30", "40", "50", "60", "70", "80", "90" },
            pages.SelectMany(page => Regex.Matches(page, @"[A-Z]\[N(\d+)\]").Cast<Match>()).Select(note => note.Groups[1].Value).OrderBy(id => id, StringComparer.Ordinal));
        foreach (string page in pages) {
            int expected = 0;
            foreach (Match note in Regex.Matches(page, @"([A-Z])\[N(\d+)\]")) {
                string label = ((char)('A' + expected++)).ToString();
                Assert.Equal(label, note.Groups[1].Value);
                Assert.Matches(@"\[R" + note.Groups[2].Value + label + @"(?!\d)", page);
            }
            Assert.True(expected > 0);
        }
    }

    [Fact]
    public void ContinuousFootnoteNumbersCountTheNotesOfRestartedSections() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("FIRST").AddFootnote("N");
        source.AddParagraph("SECOND").AddFootnote("N");
        WordSection restarted = source.AddSection();
        restarted.AddFootnoteProperties(restartNumbering: WordNoteNumberRestart.EachSection);
        restarted.AddParagraph("THIRD").AddFootnote("N");
        WordSection last = source.AddSection();
        last.AddFootnoteProperties(restartNumbering: WordNoteNumberRestart.Continuous);
        last.AddParagraph("FOURTH").AddFootnote("N");

        ConvertNotes(source, out string[] pages);
        string text = string.Concat(pages);
        foreach (string mark in new[] { "FIRST1", "SECOND2", "THIRD1", "FOURTH4" }) Assert.Contains(mark, text);
    }

    [Theory]
    [InlineData(false, "SECOND2")]
    [InlineData(true, "SECOND1")]
    public void PageNumbersGoOnBelowASectionWhoseNotesFollowIt(bool startsPage, string expected) {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].AddFootnoteProperties(restartNumbering: WordNoteNumberRestart.EachPage);
        source.AddParagraph("FIRST").AddFootnote("N");
        // A field without an end keeps the notes of its section out of the foot of the page.
        WordPartXml.EditFootnotes(source, notes => notes.Descendants<W.Paragraph>().Last().AppendChild(
            new W.Run(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin })));
        WordSection below = source.AddSection(WordSectionBreakType.Continuous);
        below.AddFootnoteProperties(restartNumbering: WordNoteNumberRestart.EachPage);
        WordParagraph second = below.AddParagraph("SECOND");
        second.PageBreakBefore = startsPage;
        second.AddFootnote("N");

        ConvertNotes(source, out string[] pages);
        string text = string.Concat(pages);
        Assert.Contains("FIRST1", text);
        Assert.Contains(expected, text);
    }

    [Theory]
    [InlineData(true, WordCompatibilityMode.Word2013, true)]
    [InlineData(false, WordCompatibilityMode.Word2013, false)]
    [InlineData(false, WordCompatibilityMode.Word2010, true)]
    public void TextAfterAPageBreakStartsAboveTheRestOfALongNoteAsInWord(bool typed, WordCompatibilityMode mode, bool shares) {
        using WordDocument source = WordDocument.Create();
        source.CompatibilitySettings.CompatibilityMode = mode;
        for (int line = 0; line < 15; line++) source.AddParagraph("FILLER");
        source.AddParagraph("REFERENCE").AddFootnote(string.Join(" ", Enumerable.Repeat("continued note text", 220)) + " NOTEEND");
        if (typed) source.AddPageBreak();
        source.AddParagraph("AFTERBREAK").PageBreakBefore = !typed;

        ConvertNotes(source, out string[] pages);
        Assert.Equal(shares ? 2 : 3, pages.Length);
        Assert.Contains("NOTEEND", pages[1]);
        Assert.Contains("AFTERBREAK", pages[pages.Length - 1]);
        if (shares) Assert.True(pages[1].IndexOf("AFTERBREAK", StringComparison.Ordinal) < pages[1].IndexOf("NOTEEND", StringComparison.Ordinal));
    }

    [Fact]
    public void AReferenceInAFrameKeepsItsNoteAtTheFootOfThePage() {
        using WordDocument source = WordDocument.Create();
        WordParagraph framed = source.AddParagraph("FRAMED");
        framed.AddFootnote("FRAMENOTE");
        framed.Edit(xml => (xml.ParagraphProperties ??= new W.ParagraphProperties()).AddChild(new W.FrameProperties { Width = "2200", Wrap = W.TextWrappingValues.Around,
            VerticalPosition = W.VerticalAnchorValues.Text, HorizontalPosition = W.HorizontalAnchorValues.Margin, XAlign = W.HorizontalAlignmentValues.Right, Y = "200" }, true));
        source.AddParagraph("BODY");

        using PdfPigDocument pdf = ConvertNotes(source, out string[] pages, "native-footnote-placement-approximated", "native-paragraph-frame-flattened");
        Assert.Contains("FRAMED1", Assert.Single(pages));
        Assert.InRange(pdf.GetPage(1).GetWords().Single(word => word.Text.Contains("FRAMENOTE")).BoundingBox.Bottom, 60D, 110D);
    }

    [Fact]
    public void EndnotesOfASectionFillItsColumnsAndCanWaitForTheNextSection() {
        using WordDocument source = WordDocument.Create();
        source.Sections[0].ColumnCount = 2;
        for (int index = 1; index <= 4; index++) source.AddParagraph("COLUMN" + index).AddEndnote("ENDNOTE" + index);
        WordSection held = source.AddSection();
        held.AddParagraph("HELDREFERENCE").AddEndnote("HELDNOTE");
        WordPartXml.EditSectionProperties(held, properties => properties.AddChild(new W.NoEndnote(), true));
        WordSection last = source.AddSection();
        last.AddParagraph("LASTREFERENCE").AddEndnote("LASTNOTE");
        WordPartXml.EditSettings(source, settings => settings.AddChild(new W.EndnoteDocumentWideProperties(
            new W.EndnotePosition { Val = W.EndnotePositionValues.SectionEnd }), true));

        using PdfPigDocument pdf = ConvertNotes(source, out string[] pages);
        UglyToad.PdfPig.Content.Word[] words = pdf.GetPage(1).GetWords().ToArray();
        double middle = pdf.GetPage(1).Width / 2D;
        UglyToad.PdfPig.Content.Word[] notes = words.Where(word => word.Text.Contains("ENDNOTE")).ToArray();
        Assert.Equal(4, notes.Length);
        Assert.Equal(2, notes.Count(word => word.BoundingBox.Left < middle));
        Assert.All(words.Where(word => word.Text.Contains("COLUMN")), body =>
            Assert.All(notes, note => Assert.True(note.BoundingBox.Top < body.BoundingBox.Bottom)));
        Assert.Equal(3, pages.Length);
        Assert.DoesNotContain("HELDNOTE", pages[1]);
        Assert.True(pages[2].IndexOf("HELDNOTE", StringComparison.Ordinal) is > 0 and int first &&
            first < pages[2].IndexOf("LASTNOTE", StringComparison.Ordinal));
    }

    [Fact]
    public void EndnotesThatWaitedFillTheColumnsOfASectionWithoutText() {
        using WordDocument source = WordDocument.Create();
        for (int index = 1; index <= 4; index++) source.AddParagraph("REFERENCE" + index).AddEndnote("ENDNOTE" + index);
        source.AddSection(WordSectionBreakType.Continuous).ColumnCount = 2;
        source.AddSection(WordSectionBreakType.Continuous).AddParagraph("LASTSECTION");
        WordPartXml.EditSectionProperties(source.Sections[0], properties => properties.AddChild(new W.NoEndnote(), true));
        WordPartXml.EditSettings(source, settings => settings.AddChild(new W.EndnoteDocumentWideProperties(
            new W.EndnotePosition { Val = W.EndnotePositionValues.SectionEnd }), true));

        using PdfPigDocument pdf = ConvertNotes(source, out string[] pages);
        Assert.Single(pages);
        UglyToad.PdfPig.Content.Word[] notes = pdf.GetPage(1).GetWords().Where(word => word.Text.Contains("ENDNOTE")).ToArray();
        Assert.Equal(4, notes.Length);
        Assert.EndsWith("LASTSECTION", pages[0]);
        Assert.Equal(2, notes.Count(word => word.BoundingBox.Left < pdf.GetPage(1).Width / 2D));
    }

    private static PdfPigDocument ConvertNotes(WordDocument source, out string[] pages, params string[] absentWarnings) {
        var result = source.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = { FontFamily = "Arial" } });
        byte[] bytes = result.ToBytes();
        Assert.DoesNotContain(result.Report.Warnings, warning => absentWarnings.Contains(warning.Code));
        PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        pages = pdf.GetPages().Select(page => Regex.Replace(page.Text, @"\s+", "")).ToArray();
        return pdf;
    }
}
