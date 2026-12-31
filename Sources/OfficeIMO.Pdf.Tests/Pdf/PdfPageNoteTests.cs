using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Footnotes of PDFs that carry no structure tags.</summary>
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

    public static TheoryData<string, string> LookAlikes => new() {
        { "a numbered list in small type", Body(700) + Lines(50, 120, 8, 12, "1. Open the window of the office.", "2. Read the report once more.", "3. Close the window again.") },
        { "small print without a mark", Body(700, "^1") + Lines(50, 100, 7, 9, "All rights reserved. No part of this report may be copied or", "sent to others without the consent of the committee.") },
        { "text of the size of the body", Body(700, "^1") + Lines(50, 100, 11, 14, "^1The committee repeats here what it said above.") },
        { "a remark with body text below it", Body(700, "^1") + Lines(50, 500, 8, 10, "^1The committee explains the figure here.") + Body(400) },
        { "a list of sources", Body(700, "^1") + Lines(50, 300, 8, 10, "^1Annual report of the committee.", "^2Report of the first office.",
            "^3Report of the second office.", "^4Report of the third office.", "^5Report of the fourth office.") },
        { "the footer of the page", Body(700, "^2") + Lines(50, 40, 8, 10, "3 Annual report") },
        { "the notes of a table", Lines(50, 700, 11, 14, "Table 1. Members of the offices by year^1")
            + string.Concat(Enumerable.Range(0, 8).Select(static row => Lines(50, 670 - row * 14, 10, 14, "Office " + (char)('A' + row)) + Lines(200, 670 - row * 14, 10, 14, (120 + row * 7).ToString(CultureInfo.InvariantCulture))
                + Lines(300, 670 - row * 14, 10, 14, (340 + row * 9).ToString(CultureInfo.InvariantCulture)) + Lines(400, 670 - row * 14, 10, 14, (560 + row * 3).ToString(CultureInfo.InvariantCulture))))
            + Lines(50, 550, 8, 10, "^1Members at the end of the year.") }
    };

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

    private static byte[] ToPdf(params string[] pages) {
        var bodies = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Count " + pages.Length + " /Kids [" + string.Join(" ", pages.Select(static (_, index) => (4 + index * 2) + " 0 R")) + "] >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
        };
        foreach (string page in pages) {
            bodies.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> /Contents " + (bodies.Count + 2) + " 0 R >>");
            bodies.Add("<< /Length " + page.Length + " >>\nstream\n" + page + "endstream");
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
