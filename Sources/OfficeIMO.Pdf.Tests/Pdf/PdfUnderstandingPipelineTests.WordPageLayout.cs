using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfUnderstandingPipelineTests {
    [Fact]
    public void TextColumnsBecomeWordColumnsWithWholeWords() {
        string[] left = {
            "The garden opens in early spring and the",
            "paths stay dry for most of the season. It is",
            "very impor-",
            "tant to water the beds in the evening when",
            "the sun is low and the soil has cooled down.",
            "Visitors can borrow tools at the gate and"
        };
        string[] right = {
            "return them before the garden closes again.",
            "The greenhouse is heated through the winter",
            "and holds the plants that need more warmth.",
            "A small shop sells seeds, pots and gloves to",
            "everyone who wants to start a bed at home."
        };
        var page = new StringBuilder(Line(50, 740, "Notes about the garden, its paths, its greenhouse and the shop next to the gate of the park", 11));
        for (int index = 0; index < left.Length; index++) page.Append(Line(50, 150 - index * 13, left[index]));
        for (int index = 0; index < right.Length; index++) page.Append(Line(320, 150 - index * 13, right[index]));

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(page.ToString()));

        Body body = word.MainDocumentPart!.Document!.Body!;
        Assert.Contains(body.Descendants<Columns>(), static columns => columns.ColumnCount?.Value == 2);
        Assert.Contains("very important to water", body.InnerText);
        // The sentence that ends the first column goes on in the second one.
        Assert.Contains(body.Descendants<Paragraph>(), static paragraph => paragraph.InnerText.Contains("at the gate and return them", StringComparison.Ordinal));
    }

    [Fact]
    public void PrintedPageNumbersOfBothKindsStayNumbers() {
        string[] numbers = { "i", "ii", "iii", "41", "42", "43" };
        string[] pages = numbers.Select(static number => Line(50, 600, "Body text of this page.") +
            "/Artifact << /Type /Pagination /Subtype /Footer >> BDC BT /F1 1 Tf 9 0 0 9 300 30 Tm (" + number + ") Tj ET EMC\n").ToArray();

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(pages));

        // One footer serves all pages; the sections say how it counts.
        Footer footer = Assert.Single(word.MainDocumentPart!.FooterParts, static part => part.Footer!.InnerText.Length > 0).Footer!;
        Assert.Contains("PAGE", footer.InnerXml);
        Assert.All(footer.Descendants<FontSize>(), static size => Assert.Equal("18", size.Val!.Value));
        PageNumberType[] numbering = word.MainDocumentPart.Document!.Body!.Descendants<PageNumberType>().ToArray();
        Assert.Equal(NumberFormatValues.LowerRoman, numbering[0].Format!.Value);
        Assert.Equal(NumberFormatValues.Decimal, Assert.Single(numbering, static type => type.Start?.Value == 41).Format!.Value);
    }

    [Fact]
    public void PageNumberFormatReachesTheColumnsOfThePage() {
        string columns = string.Concat(Enumerable.Range(0, 8).Select(static index =>
            Line(50, 600 - index * 13, "The garden opens in early spring, and the") + Line(320, 600 - index * 13, "paths stay dry for most of the season.")));
        string[] numbers = { "i", "ii", "1", "2" };
        string[] pages = numbers.Select((number, index) => (index == 2
            ? Line(50, 740, "Notes about the garden, its paths, its greenhouse and the shop next to the gate of the park", 11) + columns
            : Line(50, 600, "Body text of this page.")) + Line(300, 30, number)).ToArray();

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(pages));

        SectionProperties[] sections = word.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().ToArray();
        int restart = Array.FindIndex(sections, static section => section.GetFirstChild<PageNumberType>()?.Start?.Value == 1 &&
            section.GetFirstChild<PageNumberType>()!.Format?.Value == NumberFormatValues.Decimal);
        Assert.True(restart > 0 && sections.Skip(restart + 1).Any(static section => section.GetFirstChild<Columns>()?.ColumnCount?.Value == 2));
        Assert.All(sections.Skip(restart + 1), static section => {
            Assert.Equal(NumberFormatValues.Decimal, section.GetFirstChild<PageNumberType>()!.Format!.Value);
            Assert.Null(section.GetFirstChild<PageNumberType>()!.Start);
        });
    }

    [Fact]
    public void TableLinkStaysInItsRowWhenCellsHaveTheSameText() {
        string[][] rows = { new[] { "File", "Size", "Action" }, new[] { "Report", "12", "Download" }, new[] { "Invoice", "34", "Download" }, new[] { "Letter", "56", "Download" } };
        var page = new StringBuilder();
        for (int row = 0; row <= rows.Length; row++) page.Append("50 ").Append(720 - row * 20).Append(" m 350 ").Append(720 - row * 20).Append(" l S\n");
        for (int column = 0; column <= 3; column++) page.Append(50 + column * 100).Append(" 720 m ").Append(50 + column * 100).Append(" 640 l S\n");
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 0; column < 3; column++) page.Append(Line(55 + column * 100, 706 - row * 20, rows[row][column]));
        }
        // The link lies on the third row, "Invoice".
        string pdf = Encoding.ASCII.GetString(CreatePlainPages(page.ToString())).Replace("/MediaBox [0 0 612 792]",
            "/MediaBox [0 0 612 792] /Annots [<< /Type /Annot /Subtype /Link /Rect [254 663 302 676] /Border [0 0 0] /A << /S /URI /URI (https://example.com/invoice) >> >>]");

        using WordprocessingDocument word = ToWordPackage(Encoding.ASCII.GetBytes(pdf));

        TableRow linked = Assert.Single(word.MainDocumentPart!.Document!.Body!.Descendants<TableRow>(), static row => row.Descendants<Hyperlink>().Any());
        Assert.Equal("Invoice", linked.Elements<TableCell>().First().InnerText);
        Assert.Equal("Download", Assert.Single(linked.Descendants<Hyperlink>()).InnerText);
    }

    [Fact]
    public void LeftAndRightPagesKeepTheirOwnHeaders() {
        string[] pages = Enumerable.Range(1, 6).Select(static page => Line(50, 600, "Body text of this page.") +
            "/Artifact << /Type /Pagination /Subtype /Header >> BDC " + (page % 2 == 1 ? Line(450, 760, "The Garden " + page) : Line(50, 760, page + " A Guide")) + "EMC\n").ToArray();

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(pages));

        Assert.NotNull(word.MainDocumentPart!.DocumentSettingsPart!.Settings!.GetFirstChild<EvenAndOddHeaders>());
        HeaderReference[] references = word.MainDocumentPart.Document!.Body!.Descendants<SectionProperties>().First().Elements<HeaderReference>().ToArray();
        string Text(HeaderFooterValues type) => ((HeaderPart)word.MainDocumentPart.GetPartById(references.Single(reference => reference.Type!.Value == type).Id!.Value!)).Header!.InnerText;
        Assert.Equal("The Garden 1", Text(HeaderFooterValues.Default));
        Assert.Equal("2 A Guide", Text(HeaderFooterValues.Even));
        Assert.Equal(2, word.MainDocumentPart.HeaderParts.Count(static part => part.Header!.InnerText.Length > 0));
    }

    [Fact]
    public void NumbersOfAChartScaleAtThePageEdgeAreNoPageNumbers() {
        string scale = string.Concat(new[] { "90", "60", "30" }.Select(static (value, index) => Line(60, 765 - index * 22, value)));
        string body = Line(50, 500, "Body text of this page.");

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(body + Line(300, 30, "7"), scale + body + Line(300, 30, "8"), body + Line(300, 30, "9")));

        Assert.Contains("90", word.MainDocumentPart!.Document!.Body!.InnerText);
        Assert.All(word.MainDocumentPart.HeaderParts, static part => Assert.Equal(string.Empty, part.Header!.InnerText));
        Assert.Contains("PAGE", Assert.Single(word.MainDocumentPart.FooterParts, static part => part.Footer!.InnerText.Length > 0).Footer!.InnerXml);
    }

    private static string Line(double x, double y, string text, double size = 10) =>
        string.Format(CultureInfo.InvariantCulture, "BT /F1 {0} Tf {1} {2} Td ({3}) Tj ET\n", size, x, y, text);

    private static byte[] CreatePlainPages(params string[] contents) {
        var pdf = new StringBuilder("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        pdf.Append("2 0 obj\n<< /Type /Pages /Count ").Append(contents.Length).Append(" /Kids [");
        for (int index = 0; index < contents.Length; index++) pdf.Append(4 + index * 2).Append(" 0 R ");
        pdf.Append("] >>\nendobj\n3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n");
        for (int index = 0; index < contents.Length; index++) {
            int page = 4 + index * 2;
            pdf.Append(page).Append(" 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> /Contents ").Append(page + 1)
                .Append(" 0 R >>\nendobj\n").Append(page + 1).Append(" 0 obj\n<< /Length ").Append(contents[index].Length).Append(" >>\nstream\n").Append(contents[index]).Append("endstream\nendobj\n");
        }
        pdf.Append("trailer\n<< /Root 1 0 R /Size ").Append(4 + contents.Length * 2).Append(" >>\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
}
