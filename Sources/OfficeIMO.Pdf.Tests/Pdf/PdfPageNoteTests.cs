using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Footnotes that are read from the page, alone and beside those the structure tags link.</summary>
public sealed class PdfPageNoteTests {
    // "^1" is a raised mark.
    private static readonly string RunsOver =
        Lines(50, 192, 11, 14, "The committee looked at the figures of the last three years and found",
            "that most of the members had reported them in the same way, al-", "though some of them left out the costs^1 of the first year.^2")
        + Lines(50, 140, 11, 14, "The next paragraph says how the figures were checked and which of the",
            "offices took part, before the text goes on to say that the members who")
        + Lines(50, 100, 8, 10, "^1See the annual report for the figures of all of the offices that took", "part in the review.",
            "^2The costs were first published in the spring.");

    private static readonly string NextPage =
        Lines(50, 740, 11, 14, "had not yet replied were asked once more to send their figures to the", "office before the end of the year.")
        + Lines(50, 690, 11, 14, "Nothing else was decided at this meeting of the committee.");

    [Fact]
    public void SmallTextThatAMarkInTheBodyRefersToBecomesFootnotes() {
        using PdfDocument document = Load(RunsOver, NextPage);
        PdfDocumentReadResult read = document.Read();
        PdfLogicalPage page = read.Pages[0];

        Assert.Equal(new[] { 100D, 90D, 80D }, page.Footnotes.Select(static note => Math.Round(note.BaselineY)));
        Assert.Equal(new[] {
            "1See the annual report for the figures of all of the offices that took part in the review.",
            "2The costs were first published in the spring."
        }, page.Paragraphs.Skip(2).Select(static paragraph => paragraph.Text));
        Assert.Empty(read.Pages[1].Footnotes);
    }

    [Fact]
    public void AParagraphRunsOnOverThePageAcrossTheNotes() {
        using PdfDocument document = Load(RunsOver, NextPage);

        string[] texts = document.Read().GetParagraphContinuationGroups().Select(static group => group.Text).ToArray();

        Assert.Contains(texts, static text => text.Contains("the members who had not yet replied", StringComparison.Ordinal));
        Assert.Contains("2The costs were first published in the spring.", texts);
    }

    [Fact]
    public void ConversionsKeepTheNotesApartFromTheText() {
        using PdfDocument document = Load(RunsOver, NextPage);

        string markdown = document.ExtractMarkdown().Replace("\r\n", "\n");
        Assert.Contains("the costs[^1] of the first year.[^2]", markdown, StringComparison.Ordinal);
        Assert.Contains("\n[^2]: The costs were first published in the spring.", markdown, StringComparison.Ordinal);

        string html = document.ToHtml();
        Assert.Contains("role=\"doc-footnote\">1See the annual report", html, StringComparison.Ordinal);

        using (OfficeIMO.Word.WordDocument converted = document.ToWord())
        using (WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false)) {
            string[] notes = word.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>()
                .Where(static note => note.Type == null || note.Type.Value == FootnoteEndnoteValues.Normal).Select(static note => note.InnerText.Trim()).ToArray();
            Assert.Equal(2, notes.Length);
            Assert.StartsWith("See the annual report", notes[0], StringComparison.Ordinal);
            Assert.DoesNotContain("annual report", word.MainDocumentPart.Document!.Body!.InnerText, StringComparison.Ordinal);
        }

        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPdfHandler().Build();
        string? text = reader.ReadDocument(new MemoryStream(ToPdf(RunsOver, NextPage)), "notes.pdf").Markdown;
        Assert.Contains("[^1]", text, StringComparison.Ordinal);
    }

    [Fact]
    public void ANoteThatGoesOnOnTheNextPageStaysOneNote() {
        string first = Body(700, "^1") + Lines(50, 80, 8, 10, "^1This note is long and it goes on at the foot of the page that follows,", "where the rest of the sentence is printed above the note that");
        string second = Lines(50, 720, 11, 14, "In the next year the members reported their figures earlier than before,", "and the costs^2 were part of every one of the reports of the offices.") + Lines(50, 90, 8, 10, "belongs to that page.", "^2A second note.");
        using PdfDocument document = Load(first, second);

        string markdown = document.ExtractMarkdown().Replace("\r\n", "\n");

        Assert.Contains("above the note that belongs to that page.", markdown, StringComparison.Ordinal);
        Assert.Contains("[^2]: A second note.", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void EveryColumnHasItsOwnNotes() {
        static string Column(double x, string mark, string note) =>
            Lines(x, 700, 10, 12, Enumerable.Repeat("The text of this column runs down the page", 40).Append("and refers to its own note." + mark).ToArray())
            + Lines(x, 100, 7, 9, mark + note, "and has a second line of its own.");
        using PdfDocument document = Load(Column(50, "^1", "The left column has a note") + Column(320, "^2", "The right column has a note"));

        PdfLogicalPage page = document.Read().Pages[0];

        Assert.Equal(new[] { "1The left column has a note and has a second line of its own.", "2The right column has a note and has a second line of its own." },
            page.Paragraphs.Where(static paragraph => paragraph.Text.Contains("has a note", StringComparison.Ordinal)).Select(static paragraph => paragraph.Text));
        Assert.Equal(4, page.Footnotes.Count);
    }

    [Fact]
    public void TheSameMarkInTwoColumnsBelongsToTheNoteOfItsColumn() {
        static string Column(double x, string side) =>
            Lines(x, 700, 10, 12, Enumerable.Repeat("The text of this column runs down the page", 40).Append("and the " + side + " column refers to it.^*").ToArray())
            + Lines(x, 100, 7, 9, "^*The " + side + " column has a note", "and has a second line of its own.");
        using PdfDocument document = Load(Column(50, "left") + Column(320, "right"));

        string markdown = document.ExtractMarkdown().Replace("\r\n", "\n");

        foreach (string side in new[] { "left", "right" }) {
            string label = Regex.Match(markdown, @"\[\^([^\]]+)\]: The " + side).Groups[1].Value;
            Assert.NotEmpty(label);
            Assert.Contains("and the " + side + " column refers to it.[^" + label + "]", markdown, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void TaggedNotesWithoutPrintedMarksStaySeparateInWord() {
        string content = Tagged(0, Lines(50, 700, 11, 14, "The costs of the first year were reported late^1 by most offices."), 1)
            + Tagged(3, Lines(50, 660, 11, 14, "The offices sent their figures again^2 in the spring of the next year."), 4)
            + Tagged(2, Lines(50, 100, 8, 10, "see the annual report for the figures of all of the offices that took part"))
            + Tagged(5, Lines(50, 90, 8, 10, "first published in the spring"));
        using PdfDocument document = LoadTagged(new[] { content }, new Tag("P", 0, 0), new Tag("Reference", 0, 1), new Tag("Note", 0, 2),
            new Tag("P", 0, 3), new Tag("Reference", 0, 4), new Tag("Note", 0, 5));

        using OfficeIMO.Word.WordDocument converted = document.ToWord();
        using WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false);

        Assert.Equal(new[] { "see the annual report for the figures of all of the offices that took part", "first published in the spring" },
            word.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>()
                .Where(static note => note.Type == null || note.Type.Value == FootnoteEndnoteValues.Normal).Select(static note => note.InnerText.Trim()));
    }

    [Theory]
    [InlineData("^*")]
    // Printers raise an asterisk by its glyph, so it can stand in the run of its word.
    [InlineData("*")]
    public void AMarkInTheTextBecomesAReferenceWithOrWithoutARunOfItsOwn(string mark) {
        using PdfDocument document = Load(Body(700, mark) + Lines(50, 100, 8, 10, "*The committee explains the figure here."));

        string markdown = document.ExtractMarkdown();
        Assert.Contains("the first year[^1] and had", markdown, StringComparison.Ordinal);
        Assert.Contains("[^1]: The committee explains the figure here.", markdown, StringComparison.Ordinal);
        using OfficeIMO.Word.WordDocument converted = document.ToWord();
        using WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false);
        Assert.Equal("The committee explains the figure here.", Assert.Single(word.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>()
            .Where(static note => note.Type == null || note.Type.Value == FootnoteEndnoteValues.Normal)).InnerText.Trim());
        string text = word.MainDocumentPart.Document!.Body!.InnerText;
        Assert.Contains("the first year and had", text, StringComparison.Ordinal);
        Assert.DoesNotContain("explains the figure", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("(12,13) Tj")]
    [InlineData("(1) Tj (2,13) Tj")]
    public void AMarkWhoseDigitsStandInTwoRunsIsReplacedAsAWhole(string marks) {
        using PdfDocument document = Load(Lines(50, 700, 11, 14, "The committee looked at the figures of the last three years and found that",
                "most of the members had reported them in the same way, although some of")
            + "BT /F1 11 Tf 50 672 Td (them left out the costs) Tj /F1 6.6 Tf 3.85 Ts " + marks + " /F1 11 Tf 0 Ts ( of the first year.) Tj ET\n"
            + Note(100, "12", "The costs of the offices.") + Note(90, "13", "The costs of the members."));

        Assert.Contains("costs[^1],[^2] of the first year.", document.ExtractMarkdown(), StringComparison.Ordinal);
        using OfficeIMO.Word.WordDocument converted = document.ToWord();
        using WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false);
        Assert.Contains("the costs, of the first year.", word.MainDocumentPart!.Document!.Body!.InnerText, StringComparison.Ordinal);
        Assert.Equal(new[] { "The costs of the offices.", "The costs of the members." }, word.MainDocumentPart.FootnotesPart!.Footnotes!.Elements<Footnote>()
            .Where(static note => note.Type == null || note.Type.Value == FootnoteEndnoteValues.Normal).Select(static note => note.InnerText.Trim()));

        static string Note(int y, string mark, string text) => $"BT 50 {y} Td /F1 4.8 Tf 2.8 Ts ({mark}) Tj /F1 8 Tf 0 Ts ({text}) Tj ET\n";
    }

    [Fact]
    public void TwoMarksInOneRunLeadToTheirOwnNotes() {
        using PdfDocument document = Load(Lines(50, 700, 11, 14, "The committee looked at the figures of the last three years and found that",
                "most of the members had reported them in the same way, although some of")
            + "BT /F1 11 Tf 50 672 Td (them left out the costs) Tj /F1 6.6 Tf 3.85 Ts (1,2) Tj /F1 11 Tf 0 Ts ( of the first year.) Tj ET\n"
            + Lines(50, 100, 8, 10, "^1The costs of the offices.", "^2The costs of the members."));

        string markdown = document.ExtractMarkdown();

        Assert.Contains("costs[^1],[^2] of the first year.", markdown, StringComparison.Ordinal);
        Assert.Contains("[^1]: The costs of the offices.", markdown, StringComparison.Ordinal);
        Assert.Contains("[^2]: The costs of the members.", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void AMarkThatComesAgainLeadsToTheSameNote() {
        using PdfDocument document = Load(Lines(50, 700, 11, 14, "The committee looked at the figures of the last three years^1 and found that",
                "most of the members had reported them in the same way,^2 although some of", "them left out the offices^1 of 20 m^2 or less, which had to send them again.")
            + Lines(50, 100, 8, 10, "^1The figures of the offices.", "^2The figures of the members."));

        Assert.Contains("them left out the offices[^1] of 20 m2 or less", document.ExtractMarkdown(), StringComparison.Ordinal);

        using OfficeIMO.Word.WordDocument converted = document.ToWord();
        using WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false);
        Body body = word.MainDocumentPart!.Document!.Body!;
        Assert.Equal(2, body.Descendants<FootnoteReference>().Count());
        SimpleField again = Assert.Single(body.Descendants<SimpleField>());
        Assert.Equal("1", again.InnerText);
        BookmarkStart bookmark = Assert.Single(body.Descendants<BookmarkStart>(), start => again.Instruction!.Value!.Contains(" " + start.Name + " ", StringComparison.Ordinal));
        Assert.Single(bookmark.NextSibling<Run>()!.Elements<FootnoteReference>());
        Assert.DoesNotContain("figures of the offices", body.InnerText, StringComparison.Ordinal);
    }

    [Fact]
    public void ATaggedNoteOfAPageSelectedTwiceIsWrittenOnce() {
        string content = Tagged(0, Lines(50, 700, 11, 14, "The costs of the first year were reported late^1 by most offices."), 1)
            + Tagged(2, Lines(50, 100, 8, 10, "^1The figures of the offices."));
        byte[] pdf = TaggedPdf(new[] { content }, new Tag("P", 0, 0), new Tag("Reference", 0, 1), new Tag("Note", 0, 2));
        var twice = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1, 1) };
        using PdfDocument document = PdfDocument.Load(new MemoryStream(pdf), twice);

        string markdown = document.ExtractMarkdown();
        Assert.Single(Regex.Matches(markdown, "figures of the offices").Cast<Match>());
        Assert.Equal(2, Regex.Matches(markdown, @"late\[\^1\]").Count);

        using OfficeIMO.Word.WordDocument converted = document.ToWord(new OfficeIMO.Pdf.Word.PdfWordExportOptions { ReadOptions = twice });
        using WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false);
        Assert.Single(Regex.Matches(word.MainDocumentPart!.FootnotesPart!.Footnotes!.InnerText, "figures of the offices").Cast<Match>());
        Body body = word.MainDocumentPart.Document!.Body!;
        Assert.DoesNotContain("figures of the offices", body.InnerText, StringComparison.Ordinal);
        Assert.Single(body.Descendants<FootnoteReference>());
        Assert.Equal("1", Assert.Single(body.Descendants<SimpleField>()).InnerText);
    }

    [Fact]
    public void TheItemsOfAListInANoteStayApart() {
        using PdfDocument document = Load(Body(700, "^1") + Lines(50, 120, 8, 10, "^1The offices that took part in the review sent in:", "1\\) the figures of the first year of every one of the",
            "offices,", "2\\) the costs.", "^2Nothing else."));

        string markdown = document.ExtractMarkdown().Replace("\r\n", "\n");

        Assert.Matches(@"\[\^1\]: The offices that took part in the review sent in:\n\n    1\\?\) the figures of the first year of every one of the offices,\n\n    2\\?\) the costs\.", markdown);
        using OfficeIMO.Word.WordDocument converted = document.ToWord();
        using WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false);
        Assert.Contains(word.MainDocumentPart!.FootnotesPart!.Footnotes!.Elements<Footnote>(), static note => note.Elements<Paragraph>().Count() == 3);
    }

    [Fact]
    public void MarksInRightToLeftTextBecomeReferences() {
        // A line of Hebrew letters painted from left to right, so its runs hold reversed text.
        static string Line(double y, double size, string left, string mark, string right) => FormattableString.Invariant(
            $"BT /F2 {size} Tf 50 {y} Td ({left}) Tj /F2 {size * 0.6} Tf {size * 0.35} Ts ({mark}) Tj /F2 {size} Tf 0 Ts ({right}) Tj ET\n");
        using PdfDocument document = Load(Line(700, 11, "BCDE FGHIJK LMNOP QRST", "", " BCDEF GHIJ KLMNO PQRSTU") + Line(686, 11, ".KLMN OPQR", "1", "STUV BCDEFGH 2024 IJKL MNOPQ")
            + Line(100, 8, ".LMNO PQRS TUVB CDEF GHIJK", "", "") + "BT /F2 5 Tf 182 103 Td (1) Tj ET\n");

        string markdown = document.ExtractMarkdown();

        Assert.Matches(@"\p{IsHebrew}\[\^1\] ?\p{IsHebrew}", markdown);
        Assert.Matches(@"\[\^1\]: \p{IsHebrew}", markdown);
        using OfficeIMO.Word.WordDocument converted = document.ToWord();
        using WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false);
        Assert.Single(word.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>());
    }

    [Fact]
    public void AShortLineOfChineseTextCanReferToANote() {
        using PdfDocument document = Load("BT /F2 11 Tf 50 700 Td (abcdefg) Tj /F2 6.6 Tf 3.85 Ts (1) Tj /F2 11 Tf 0 Ts (hijklm) Tj ET BT /F2 5 Tf 50 103 Td (1) Tj /F2 8 Tf 5 -3 Td (nopqrstu) Tj ET\n");

        Assert.Equal(2, Regex.Matches(document.ExtractMarkdown(), @"\[\^1\]").Count);
    }

    [Fact]
    public void ANoteThatListsManyNumbersIsFound() {
        using PdfDocument document = Load(Body(700, "^1") + Lines(50, 100, 8, 10, "^1The act was changed in the gazette of 2021, items 1163, 1243, 1551, 1574,",
            "2105, 2133, 2232, 2269, 2270, 2328, 2376, 2427, 2430, 2490, 2501, 2502, 2507, 2518,", "1079, 1265, 1301, 1358, 1459, 1512, 1561, 1692, 1846."));

        Assert.Contains("[^1]: The act was changed", document.ExtractMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void AMarkAtTheEndOfARightToLeftLineIsNotItsLabel() {
        // The line ends at its left edge, so the mark stands there and comes last among the runs in reading order.
        using PdfDocument document = Load("BT /F2 11 Tf 54 700 Td (.BCDE FGHIJK LMNOP QRST BCDEF GHIJ KLMNO PQRSTU) Tj ET BT /F2 6.6 Tf 50 703.85 Td (1) Tj ET\n"
            + "BT /F2 8 Tf 50 100 Td (.LMNO PQRS TUVB CDEF GHIJK) Tj /F2 5 Tf 3 Ts (1) Tj ET\n");

        Assert.Single(document.Read().Pages[0].Footnotes);
    }

    [Fact]
    public void AMarkInAListItemBecomesAWordFootnote() {
        using PdfDocument document = Load(Lines(50, 720, 11, 14, "The committee looked at these costs of the offices in the last three years:")
            + Lines(50, 700, 11, 14, "- the costs of the first year^1") + Lines(50, 686, 11, 14, "- the costs of the second year")
            + Lines(50, 100, 8, 10, "^1The costs were first published in the spring."));

        using OfficeIMO.Word.WordDocument converted = document.ToWord();
        using WordprocessingDocument word = WordprocessingDocument.Open(new MemoryStream(converted.ToBytes()), false);
        Paragraph item = word.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().Single(static paragraph => paragraph.Descendants<FootnoteReference>().Any());
        Assert.Equal("the costs of the first year", item.InnerText.Trim());
        Assert.NotNull(item.ParagraphProperties?.NumberingProperties);
        Assert.DoesNotContain("first published", word.MainDocumentPart.Document.Body.InnerText, StringComparison.Ordinal);
    }

    [Fact]
    public void AMarkInsideARunOfRightToLeftTextBecomesAReference() {
        using PdfDocument document = Load("BT /F2 11 Tf 50 700 Td (.BCDE FGHIJK LMNOP* QRST BCDEF GHIJ KLMNO PQRSTU) Tj ET\n"
            + "BT /F2 8 Tf 50 100 Td (.LMNO PQRS TUVB CDEF GHIJK *) Tj ET\n");

        Assert.Matches(@"\p{IsHebrew} ?\[\^1\] ?\p{IsHebrew}", document.ExtractMarkdown());
    }

    [Fact]
    public void AMarkReadOnTheOtherSideOfAYearInRightToLeftTextBecomesAReference() {
        using PdfDocument document = Load("BT /F2 11 Tf 50 700 Td (KLMNO PQRSTU ) Tj /F2 6.6 Tf 3.85 Ts (1) Tj /F2 11 Tf 0 Ts (.) Tj (2020 BCDE FGHIJK LMNOP QRST) Tj ET\n"
            + "BT /F2 8 Tf 50 100 Td (.LMNO PQRS TUVB CDEF GHIJK) Tj /F2 5 Tf 3 Ts (1) Tj ET\n");

        Assert.Equal(2, Regex.Matches(document.ExtractMarkdown(), @"\[\^1\]").Count);
    }

    [Fact]
    public void TwoMarksReadAsALineOfTheirOwnLeadToTheirNotes() {
        using PdfDocument document = Load("BT /F1 6 Tf 172 706 Td (1, 2) Tj ET\n" + Lines(50, 700, 11, 14, "The costs of all offices      were sent in by the members") + Lines(50, 100, 8, 10, "^1The costs of the first year.", "^2The costs of the second year."));

        Assert.Equal(2, document.Read().Pages[0].Footnotes.Count);
    }

    [Fact]
    public void AMarkOfABoxWithItsOwnNoteIsNotLinkedToTheNoteOfThePage() {
        using PdfDocument document = Load(Body(720, "^1") + Lines(50, 660, 8, 10, "^1The note of the box stands right below the box.") + Body(600, "^1")
            + Lines(50, 100, 8, 10, "^1The costs were first published in the spring."));

        string markdown = document.ExtractMarkdown();

        Assert.Equal(2, Regex.Matches(markdown, @"\[\^1\]").Count);
        Assert.True(markdown.IndexOf("[^1]", StringComparison.Ordinal) > markdown.IndexOf("The note of the box", StringComparison.Ordinal));
        Assert.Contains("[^1]: The costs were", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void ShortEndsOfNotesAreNoCells() {
        using PdfDocument document = Load(Body(700, "^1") + Body(640, "^2") + Body(580, "^3") + Lines(50, 100, 8, 10, "^1Office file, number 2023-", "10157.", "^2Office file, number 2023-", "11922.",
            "^3Office file, number 2023-", "13977."));

        Assert.Equal(3, Regex.Matches(document.ExtractMarkdown(), @"(?m)^\[\^\d\]: ").Count);
    }

    [Fact]
    public void AHeadingThatEndsWithAMarkIsNoTitleOfTheNotes() {
        using PdfDocument document = Load(Body(700) + Lines(50, 640, 14, 16, "The costs of the offices.^1") + Lines(50, 616, 8, 10, "^1The costs were first published in the spring."));

        Assert.Single(document.Read().Pages[0].Footnotes);
    }

    [Fact]
    public void NotesBesideAChartInTheNextColumnAreFound() {
        using PdfDocument document = Load(Lines(50, 700, 10, 12, Enumerable.Repeat("The text of the left column runs down", 40).Append("and refers to its own note.^1").ToArray())
            + Lines(50, 100, 8, 10, "^1The left column has a note that fills", "the whole width of the column above.", "It ends here.")
            + Lines(191, 88, 5, 8, "Source: the offices of the committee.", "The offices are listed by year."));

        Assert.Contains("[^1]: The left column has a note that fills the whole width of the column above. It ends here.", document.ExtractMarkdown(), StringComparison.Ordinal);
        Assert.Equal(new[] { 100D, 90D, 80D }, document.Read().Pages[0].Footnotes.Select(static line => Math.Round(line.BaselineY)));
    }

    [Fact]
    public void NotesUnderATableBelongToTheTextWhenOneOfTheirMarksStandsThere() {
        using PdfDocument document = Load(Lines(50, 720, 14, 16, "Income^1") + Body(690, "^2") + Table(600)
            + Lines(50, 480, 8, 10, "^1The annex lists the income of the offices.", "^2The costs were first published in the spring."));

        Assert.Equal(2, document.Read().Pages[0].Footnotes.Count);
    }

    [Fact]
    public void ADividerInTheNextColumnIsNoSeparatorOfTheNotes() {
        using PdfDocument document = Load(Lines(50, 700, 10, 12, Enumerable.Repeat("The text of the left column runs down", 40).ToArray()) + Lines(50, 112, 10, 12, "----------")
            + Lines(320, 700, 10, 12, Enumerable.Repeat("The text of the right column runs down", 40).Append("and refers to its own note.^1").ToArray())
            + Lines(320, 100, 7, 9, "^1The right column has a note."));

        PdfLogicalPage page = document.Read().Pages[0];

        Assert.Single(page.Footnotes);
        Assert.Contains(page.Paragraphs, static paragraph => paragraph.Text.Contains("-----", StringComparison.Ordinal));
    }

    [Fact]
    public void NotesCountTowardsTheElementsOfAPage() {
        PdfReadDocument document = PdfReadDocument.Open(ToPdf(RunsOver));
        using PdfDocument source = Load(RunsOver);
        PdfUnderstandingPageResult read = source.Read().Pages[0].Analysis;
        // A stage of the caller can return the whole page as one region.
        var region = new PdfUnderstandingRegion(read.Lines.ToArray());
        var page = new PdfUnderstandingPageResult(1, read.DecodedRuns, read.Words, read.Lines, new[] { region }, new[] { region },
            Array.Empty<PdfReadingOrderEvidence>(), new[] { new PdfUnderstandingSemanticElement(region, PdfUnderstandingSemanticKind.Paragraph, 0.8D) },
            Array.Empty<PdfUnderstandingStageTrace>());
        Assert.Equal(3, Enrich(3));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => Enrich(2));

        Assert.Equal(nameof(PdfUnderstandingPipelineOptions.MaxRegionsPerPage), exception.LimitName);

        int Enrich(int maximum) => PdfDocumentSemanticEnricher.Enrich(document, new[] { 1 }, new[] { page }, new PdfTextLayoutOptions(), maximum, 1_000_000,
            true, CancellationToken.None)[0].Elements.Count;
    }

    [Fact]
    public void NotesTheTagsLinkAreFootnotesAndLetTheTextAboveThemRunOn() {
        string first = Tagged(0, Lines(50, 140, 11, 14, "The next paragraph says how the figures were checked^1 and which of the",
                "offices took part, before the text goes on to say that the members who"), 1)
            + Tagged(2, Lines(50, 100, 8, 10, "1 See the annual report for the figures of all of the offices that took", "part in the review."));
        using PdfDocument document = LoadTagged(new[] { first, Tagged(0, NextPage) },
            new Tag("P", 0, 0), new Tag("Reference", 0, 1), new Tag("Note", 0, 2), new Tag("P", 1, 0));
        PdfDocumentReadResult read = document.Read();

        Assert.Equal(new[] { 100D, 90D }, read.Pages[0].Footnotes.Select(static note => Math.Round(note.BaselineY)));
        Assert.Equal("1 See the annual report for the figures of all of the offices that took part in the review.", read.Pages[0].Paragraphs.Last().Text);
        Assert.Contains(read.GetParagraphContinuationGroups(), static group => group.Text.Contains("the members who had not yet replied", StringComparison.Ordinal));
        Assert.Contains("role=\"doc-footnote\">1 See the annual report", document.ToHtml(), StringComparison.Ordinal);
        Assert.Contains("[^1]: See the annual report", document.ExtractMarkdown(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Note")]
    [InlineData("P")]
    public void ANoteTaggedInsideTheListItemOfItsMarkIsNoPartOfTheItem(string role) {
        string content = Tagged(0, Body(700)) + Tagged(1, Lines(50, 600, 11, 14, "- the costs of the first year^1"), 2)
            + Tagged(3, Lines(50, 100, 8, 10, "1 The costs were first published in the spring."));
        using PdfDocument document = LoadTagged(new[] { content }, new Tag("P", 0, 0), new Tag("L", 0, null, new Tag("LI", 0, null,
            new Tag("LBody", 0, 1), new Tag("Reference", 0, 2), new Tag(role, 0, 3))));

        PdfLogicalPage page = document.Read().Pages[0];

        Assert.Single(page.Footnotes);
        Assert.DoesNotContain("published", Assert.Single(page.ListItems).Text, StringComparison.Ordinal);
        Assert.Contains("- the costs of the first year[^1]", document.ExtractMarkdown(), StringComparison.Ordinal);
        Assert.Contains("[^1]: The costs were first published in the spring.", document.ExtractMarkdown(), StringComparison.Ordinal);
    }

    [Fact]
    public void ATaggedNoteThatHoldsAListKeepsItsItems() {
        string content = Tagged(0, Body(700, "^1"), 1) + Tagged(2, Lines(50, 120, 8, 10, "1 The offices that took part were:"))
            + Tagged(3, Lines(60, 110, 8, 10, "- the first office")) + Tagged(4, Lines(60, 100, 8, 10, "- the second office"));
        using PdfDocument document = LoadTagged(new[] { content }, new Tag("P", 0, 0), new Tag("Reference", 0, 1), new Tag("Note", 0, null,
            new Tag("P", 0, 2), new Tag("L", 0, null, new Tag("LI", 0, 3), new Tag("LI", 0, 4))));

        PdfLogicalPage page = document.Read().Pages[0];

        Assert.Equal(new[] { "the first office", "the second office" }, page.ListItems.Select(static item => item.Text));
        Assert.Contains("The offices that took part were:", document.ExtractMarkdown(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NotesTheTagsLeaveOutAreReadFromThePageBesideTaggedOnes(bool leftIsTagged) {
        // The small mark of a note stands on a line of its own, a little above the text.
        static string Column(double x, int mcid, char mark, string side) =>
            Tagged(mcid, Lines(x, 700, 10, 12, Enumerable.Repeat("The text of the " + side + " column runs down the page", 40).Append("and refers to its own note.^" + mark).ToArray()), mcid + 1)
            + Tagged(mcid + 2, Lines(x, 103, 4, 4, mark.ToString()) + Lines(x + 8, 100, 7, 9, "The " + side + " column has a note", "and has a second line of its own."));
        string left = leftIsTagged ? "Note" : "P", right = leftIsTagged ? "P" : "Note";
        using PdfDocument document = LoadTagged(new[] { Column(50, 0, '1', "left") + Column(320, 3, '2', "right") },
            new Tag("P", 0, 0), new Tag("Reference", 0, 1), new Tag(left, 0, 2), new Tag("P", 0, 3), new Tag("Reference", 0, 4), new Tag(right, 0, 5));

        string[] notes = document.ExtractMarkdown().Replace("\r\n", "\n").Split('\n').Where(static line => line.Contains("has a note", StringComparison.Ordinal)).ToArray();

        Assert.Equal(new[] { "[^1]: The left column has a note and has a second line of its own.", "[^2]: The right column has a note and has a second line of its own." }, notes);
        Assert.Equal(2, document.Read().Pages[0].Paragraphs.Count(static paragraph => paragraph.Text.Contains("has a note", StringComparison.Ordinal)));
    }

    public static TheoryData<string, string> LookAlikes => new() {
        { "a numbered list in small type", Body(700) + Lines(50, 120, 8, 12, "1. Open the window of the office.", "2. Read the report once more.", "3. Close the window again.") },
        { "small print without a mark", Body(700, "^1") + Lines(50, 100, 7, 9, "All rights reserved. No part of this report may be copied or", "sent to others without the consent of the committee.") },
        { "text of the size of the body", Body(700, "^1") + Lines(50, 100, 11, 14, "^1The committee repeats here what it said above.") },
        { "a remark with body text below it", Body(700, "^1") + Lines(50, 500, 8, 10, "^1The committee explains the figure here.") + Body(400) },
        { "a remark with two lines of body text below it", Body(700, "^1") + Lines(50, 500, 8, 10, "^1The committee explains the figure here.")
            + Lines(50, 400, 11, 14, "The next year starts with a new count of", "the members of all offices.") },
        { "a list of sources", Body(700, "^1") + Lines(50, 300, 8, 10, "^1Annual report of the committee.", "^2Report of the first office.",
            "^3Report of the second office.", "^4Report of the third office.", "^5Report of the fourth office.") },
        { "the footer of the page", Body(700, "^2") + Lines(50, 40, 8, 10, "3 Annual report") },
        { "the notes of a table", Lines(50, 700, 11, 14, "Table 1. Members of the offices by year^1") + Table(670)
            + Lines(50, 550, 8, 10, "^1Members at the end of the year.") },
        { "the dates of a list when the text has its mark in brackets", Body(700).Replace("first year", "first year) Tj /F1 6.6 Tf 3.85 Ts (\\(4\\)) Tj /F1 11 Tf 0 Ts (")
            + Lines(50, 300, 8, 12, "4 October", "11 October", "18 October") }
    };

    private static string Table(double y) => string.Concat(Enumerable.Range(0, 8).Select(row => Lines(50, y - row * 14, 10, 14, "Office " + (char)('A' + row))
        + Lines(200, y - row * 14, 10, 14, (120 + row * 7).ToString(CultureInfo.InvariantCulture)) + Lines(300, y - row * 14, 10, 14, (340 + row * 9).ToString(CultureInfo.InvariantCulture))
        + Lines(400, y - row * 14, 10, 14, (560 + row * 3).ToString(CultureInfo.InvariantCulture))));

    [Theory]
    [MemberData(nameof(LookAlikes))]
    public void TextThatOnlyLooksLikeANoteStaysWhereItIs(string what, string content) {
        using PdfDocument document = Load(content);
        using PdfDocument note = Load(Body(700, "^1") + Lines(50, 100, 8, 10, "^1The committee explains the figure here."));

        Assert.Single(note.Read().Pages[0].Footnotes);
        Assert.True(document.Read().Pages[0].Footnotes.Count == 0, what);
    }

    private static string Body(double y, string mark = "") => Lines(50, y, 11, 14, "The committee looked at the figures of the last three years and found that",
        "most of the members had reported them in the same way, although some of", "them left out the costs of the first year" + mark + " and had to send them again.");

    private static string Lines(double x, double y, double size, double leading, params string[] lines) {
        var content = new StringBuilder();
        foreach (string line in lines) {
            content.Append(FormattableString.Invariant($"BT /F1 {size} Tf {x} {y} Td "));
            string[] parts = line.Split('^');
            if (parts[0].Length > 0) content.Append('(').Append(parts[0]).Append(") Tj ");
            foreach (string part in parts.Skip(1)) {
                content.Append(FormattableString.Invariant($"/F1 {size * 0.6} Tf {size * 0.35} Ts ({part[0]}) Tj /F1 {size} Tf 0 Ts "));
                if (part.Length > 1) content.Append('(').Append(part, 1, part.Length - 1).Append(") Tj ");
            }
            content.Append("ET\n");
            y -= leading;
        }
        return content.ToString();
    }

    private static PdfDocument Load(params string[] pages) => PdfDocument.Load(new MemoryStream(ToPdf(pages)));

    /// <summary>A structure element with a piece of marked content of a page, its children, or both.</summary>
    private sealed record Tag(string Role, int Page, int? Content, params Tag[] Children);

    /// <summary>Marks content with a number, and the raised marks in it with another one.</summary>
    private static string Tagged(int number, string content, int? mark = null) {
        string start = "/Span << /MCID " + number + " >> BDC\n";
        if (mark.HasValue) content = Regex.Replace(content, @"(/F1 \S+ Tf \S+ Ts \(.\) Tj )", "EMC /Span << /MCID " + mark + " >> BDC $1EMC " + start);
        return start + content + "EMC\n";
    }

    private static PdfDocument LoadTagged(string[] pages, params Tag[] tags) => PdfDocument.Load(new MemoryStream(TaggedPdf(pages, tags)));

    private static byte[] TaggedPdf(string[] pages, params Tag[] tags) {
        var elements = new List<string>();
        int first = 4 + pages.Length * 2, root = first;
        elements.Add(string.Empty);
        elements[0] = "<< /Type /StructTreeRoot /K [" + Add(new Tag("Document", 0, null, tags), root) + "] >>";
        return ToPdf(pages, elements);

        string Add(Tag tag, int parent) {
            int number = first + elements.Count;
            elements.Add(string.Empty);
            IEnumerable<string> content = tag.Content.HasValue ? new[] { tag.Content.Value.ToString(CultureInfo.InvariantCulture) } : Array.Empty<string>();
            string children = string.Join(" ", content.Concat(tag.Children.Select(child => Add(child, number))));
            elements[number - first] = "<< /Type /StructElem /S /" + tag.Role + " /P " + parent + " 0 R /Pg " + (4 + tag.Page * 2) + " 0 R /K [" + children + "] >>";
            return number + " 0 R";
        }
    }

    private static byte[] ToPdf(params string[] pages) => ToPdf(pages, Array.Empty<string>());

    private static byte[] ToPdf(string[] pages, IReadOnlyCollection<string> structure) {
        var bodies = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R" + (structure.Count > 0 ? " /MarkInfo << /Marked true >> /StructTreeRoot " + (4 + pages.Length * 2) + " 0 R" : string.Empty) + " >>",
            "<< /Type /Pages /Count " + pages.Length + " /Kids [" + string.Join(" ", pages.Select(static (_, index) => (4 + index * 2) + " 0 R")) + "] >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
        };
        bool mapped = pages.Any(static page => page.Contains("/F2 ", StringComparison.Ordinal));
        int mappedFont = 4 + pages.Length * 2 + structure.Count;
        foreach (string page in pages) {
            bodies.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R" + (mapped ? " /F2 " + mappedFont + " 0 R" : string.Empty) + " >> >> /Contents " + (bodies.Count + 2) + " 0 R >>");
            bodies.Add("<< /Length " + page.Length + " >>\nstream\n" + page + "endstream");
        }
        bodies.AddRange(structure);
        if (mapped) {
            // Capital letters are Hebrew and small ones are Chinese.
            const string Map = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap 1 begincodespacerange <00> <FF> endcodespacerange\n"
                + "3 beginbfrange <20> <40> <0020> <41> <5A> <05D0> <61> <7A> <5360> endbfrange endcmap end end\n";
            bodies.Add("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /ToUnicode " + (mappedFont + 1) + " 0 R >>");
            bodies.Add("<< /Length " + Map.Length + " >>\nstream\n" + Map + "endstream");
        }
        var pdf = new StringBuilder("%PDF-1.7\n");
        var offsets = new List<int>();
        for (int index = 0; index < bodies.Count; index++) {
            offsets.Add(pdf.Length);
            pdf.Append(index + 1).Append(" 0 obj\n").Append(bodies[index]).Append("\nendobj\n");
        }
        int xref = pdf.Length;
        pdf.Append("xref\n0 ").Append(bodies.Count + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) pdf.Append(offset.ToString("D10", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Size ").Append(bodies.Count + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
}
