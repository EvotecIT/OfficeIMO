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
        var page = new StringBuilder(Line(50, 740, "Important notes about the garden, its paths and the shop next to the gate of the park", 11));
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
            ? Line(50, 740, "Important notes about the garden, its paths and the shop next to the gate of the park", 11) + columns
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
    public void WordsDividedInATableCellAreJoined() {
        var page = new StringBuilder("0 0 0 RG 0.5 w\n");
        foreach (int y in new[] { 720, 700, 640, 620 }) page.Append("50 ").Append(y).Append(" m 350 ").Append(y).Append(" l S\n");
        foreach (int x in new[] { 50, 150, 350 }) page.Append(x).Append(" 720 m ").Append(x).Append(" 620 l S\n");
        page.Append(Line(55, 706, "Plan")).Append(Line(155, 706, "Rules")).Append(Line(55, 686, "Savings"))
            .Append(Line(155, 686, "Money for the retire-")).Append(Line(155, 674, "ment is kept for pre- and post-tax pay un-")).Append(Line(155, 662, "der the plan"))
            .Append(Line(55, 626, "Other")).Append(Line(155, 626, "None"))
            .Append(Line(50, 500, "Your retirement plan falls under these rules."));

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(page.ToString()));

        Assert.Contains(word.MainDocumentPart!.Document!.Body!.Descendants<TableCell>(),
            static cell => cell.InnerText == "Money for the retirement is kept for pre- and post-tax pay under the plan");
    }

    [Fact]
    public void LinkedTableCellKeepsItsFormat() {
        string[][] rows = { new[] { "Name", "Page" }, new[] { "Report and notes", "Download" }, new[] { "Invoice", "Open" }, new[] { "Letter", "Open" } };
        var page = new StringBuilder("0 0 0 RG 0.5 w\n");
        for (int row = 0; row <= rows.Length; row++) page.Append("50 ").Append(720 - row * 20).Append(" m 350 ").Append(720 - row * 20).Append(" l S\n");
        for (int column = 0; column <= 2; column++) page.Append(50 + column * 150).Append(" 720 m ").Append(50 + column * 150).Append(" 640 l S\n");
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 0; column < 2; column++) page.Append(Line(55 + column * 150, 706 - row * 20, rows[row][column], 8));
        }
        string pdf = Encoding.ASCII.GetString(CreatePlainPages(page.ToString())).Replace("/BaseFont /Helvetica ", "/BaseFont /Helvetica-Bold ").Replace("/MediaBox [0 0 612 792]",
            "/MediaBox [0 0 612 792] /Annots [<< /Type /Annot /Subtype /Link /Rect [54 683 82 696] /Border [0 0 0] /A << /S /URI /URI (https://example.com/report) >> >>]");

        using WordprocessingDocument word = ToWordPackage(Encoding.ASCII.GetBytes(pdf));

        TableCell cell = Assert.Single(word.MainDocumentPart!.Document!.Body!.Descendants<TableCell>(), static candidate => candidate.Descendants<Hyperlink>().Any());
        Run[] runs = cell.Descendants<Run>().Where(static run => run.InnerText.Trim().Length > 0).ToArray();
        Assert.Equal("Report", Assert.Single(cell.Descendants<Hyperlink>()).InnerText);
        Assert.Equal(2, runs.Length);
        Assert.All(runs, static run => {
            Assert.Equal("16", run.RunProperties!.FontSize!.Val!.Value);
            Assert.NotNull(run.RunProperties.Bold);
        });
        Assert.NotEqual("0000FF", runs[1].RunProperties!.Color?.Val?.Value, StringComparer.OrdinalIgnoreCase);
    }

    [Fact]
    public void IndexColumnsAreReadOneAfterTheOther() {
        // The entries stand at different heights except for some that meet, and don't fill the width of their column.
        var page = new StringBuilder();
        for (int column = 0; column < 3; column++) {
            for (int entry = 0; entry < 20; entry++) {
                page.Append(Line(50 + column * 170 + (entry % 3 == 1 ? 12 : 0), 700 - entry * (9 + column), "Entry " + (char)('A' + column) + entry + (entry % 4 == 0 ? " of the garden index" : " roses"), 8));
            }
        }

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(page.ToString()));

        string text = word.MainDocumentPart!.Document!.Body!.InnerText;
        int[] order = Enumerable.Range(0, 60).Select(index => text.IndexOf("Entry " + (char)('A' + index / 20) + index % 20 + " ", StringComparison.Ordinal)).ToArray();
        Assert.DoesNotContain(-1, order);
        Assert.Equal(order.OrderBy(static value => value), order);
    }

    [Fact]
    public void LabelOfAnIconStaysOutOfTheTextBesideIt() {
        string page = Line(50, 720, "This text runs across the whole column.") +
            Line(73, 690, "You may be able to visit the green-") +
            Line(50, 680, "TIP", 8) + Line(73, 680, "house in the winter as well as in the") +
            Line(50, 670, "summer, when all of the paths are dry.") +
            Line(50, 640, "The greenhouse has its own paragraph after the hint.");

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(page));

        Paragraph[] paragraphs = word.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().ToArray();
        Assert.Contains(paragraphs, static paragraph => paragraph.InnerText.Contains("visit the greenhouse in the winter", StringComparison.Ordinal));
        Assert.Contains(paragraphs, static paragraph => paragraph.InnerText.Trim() == "TIP");
    }

    [Fact]
    public void TitleOnTwoLinesStaysTogether() {
        // Tags can make a title and its subtitle headings of their own.
        string content = "/H1 << /MCID 0 >> BDC " + Line(50, 720, "The Garden Handbook", 40) + "EMC\n/H2 << /MCID 1 >> BDC " + Line(50, 676, "for Beginners", 40) + "EMC\n";
        byte[] pdf = BuildClassicPdf(
            "<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 6 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R /StructParents 0 >>",
            "<< /Length " + content.Length + " >>\nstream\n" + content + "endstream",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Type /StructTreeRoot /K [7 0 R 8 0 R] /ParentTree 9 0 R /ParentTreeNextKey 1 >>",
            "<< /Type /StructElem /S /H1 /P 6 0 R /Pg 3 0 R /K 0 >>",
            "<< /Type /StructElem /S /H2 /P 6 0 R /Pg 3 0 R /K 1 >>",
            "<< /Nums [0 [7 0 R 8 0 R]] >>");

        using WordprocessingDocument word = ToWordPackage(pdf);

        Paragraph second = Assert.Single(word.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>(), static paragraph => paragraph.InnerText == "for Beginners");
        Assert.StartsWith("Heading", second.ParagraphProperties!.ParagraphStyleId!.Val!.Value);
        Assert.Equal("0", second.ParagraphProperties.SpacingBetweenLines!.Before!.Value);
    }

    [Fact]
    public void LetterBulletsBecomeNestedItems() {
        string page = Line(50, 720, "The garden has these rules:") +
            Line(60, 700, "\\267") + Line(75, 700, "Keep to the paths") +
            Line(80, 686, "o").Replace("/F1", "/F2") + Line(95, 686, "Paths are open all day") +
            Line(80, 672, "o").Replace("/F1", "/F2") + Line(95, 672, "Gates close at night") +
            Line(60, 658, "\\267") + Line(75, 658, "Leave the flowers");

        string pdf = Encoding.ASCII.GetString(CreatePlainPages(page)).Replace("/F1 3 0 R", "/F1 3 0 R /F2 << /Type /Font /Subtype /Type1 /BaseFont /Courier >>");

        using WordprocessingDocument word = ToWordPackage(Encoding.ASCII.GetBytes(pdf));

        Paragraph[] items = word.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().Where(static paragraph => paragraph.ParagraphProperties?.NumberingProperties != null).ToArray();
        Assert.Equal(new[] { "Keep to the paths", "Paths are open all day", "Gates close at night", "Leave the flowers" }, items.Select(static item => item.InnerText.Trim()));
        Assert.Equal(new[] { 0, 1, 1, 0 }, items.Select(static item => item.ParagraphProperties!.NumberingProperties!.NumberingLevelReference!.Val!.Value));
    }

    [Fact]
    public void TitleAndPageNumberBesideALeaderKeepTheirOwnLinks() {
        string pdf = Encoding.ASCII.GetString(CreatePlainPages(Line(50, 700, "Yearly report ........................ 12")))
            .Replace("/MediaBox [0 0 612 792]", "/MediaBox [0 0 612 792] /Annots [<< /Type /Annot /Subtype /Link /Rect [49 697 111 711] /Border [0 0 0] /A << /S /URI /URI (https://example.com/report) >> >>" +
                " << /Type /Annot /Subtype /Link /Rect [181 697 200 711] /Border [0 0 0] /A << /S /URI /URI (https://example.com/page) >> >>]");

        using WordprocessingDocument word = ToWordPackage(Encoding.ASCII.GetBytes(pdf));

        MainDocumentPart main = word.MainDocumentPart!;
        Assert.Equal(new[] { ("Yearly report", "https://example.com/report"), ("12", "https://example.com/page") }, main.Document!.Body!.Descendants<Hyperlink>()
            .Select(link => (link.InnerText, main.HyperlinkRelationships.Single(relationship => relationship.Id == link.Id!.Value).Uri.ToString())));
    }

    [Fact]
    public void LinkOverAPictureStaysOnThePicture() {
        string pdf = Encoding.ASCII.GetString(CreatePlainPages(Line(50, 720, "Text above the badge.") +
                "q 60 0 0 60 50 600 cm BI /W 2 /H 2 /CS /G /BPC 8 /F /AHx ID 00804020> EI Q\n" + Line(50, 560, "Text below the badge.")))
            .Replace("/MediaBox [0 0 612 792]", "/MediaBox [0 0 612 792] /Annots [<< /Type /Annot /Subtype /Link /Rect [50 600 110 660] /Border [0 0 0] /A << /S /URI /URI (https://example.com/badge) >> >>]");

        using WordprocessingDocument word = ToWordPackage(Encoding.ASCII.GetBytes(pdf));

        Assert.Equal("https://example.com/badge", Assert.Single(word.MainDocumentPart!.HyperlinkRelationships).Uri.ToString());
        Assert.DoesNotContain("example.com", word.MainDocumentPart.Document!.Body!.InnerText);
    }

    [Theory]
    [InlineData(PdfWordImageImport.Embedded)]
    [InlineData(PdfWordImageImport.EmbeddedWithPlaceholders)]
    public void LinkOverAPictureThatCannotBeEmbeddedStaysInTheText(PdfWordImageImport import) {
        // A raw JPEG 2000 codestream, which Word does not read.
        const string picture = "FF4FFF51002900000000000200000002000000000000000000000002000000020000000000000000000107010100FFD9>";
        string pdf = Encoding.ASCII.GetString(CreatePlainPages(Line(50, 720, "Text above the badge.") + "q 60 0 0 60 50 600 cm /Im1 Do Q\n" + Line(50, 560, "Text below the badge.")))
            .Replace("/Resources << ", "/Annots [<< /Type /Annot /Subtype /Link /Rect [50 600 110 660] /Border [0 0 0] /A << /S /URI /URI (https://example.com/badge) >> >>] /Resources << /XObject << /Im1 9 0 R >> ")
            .Replace("trailer\n", "9 0 obj\n<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter [/ASCIIHexDecode /JPXDecode] /Length " +
                picture.Length + " >>\nstream\n" + picture + "\nendstream\nendobj\ntrailer\n").Replace("/Size 6", "/Size 10");

        using WordprocessingDocument word = ToWordPackage(Encoding.ASCII.GetBytes(pdf), new PdfWordExportOptions { ImageImport = import });

        Assert.Empty(word.MainDocumentPart!.ImageParts);
        Assert.Equal("https://example.com/badge", Assert.Single(word.MainDocumentPart.HyperlinkRelationships).Uri.ToString());
        Assert.Contains("https://example.com/badge", Assert.Single(word.MainDocumentPart.Document!.Body!.Descendants<Hyperlink>()).InnerText);
    }

    [Fact]
    public void LinkAroundAPictureLeadsToItsPage() {
        // A line of a table of contents drawn as a picture that is a little smaller than its link.
        string pdf = Encoding.ASCII.GetString(CreatePlainPages(Line(50, 720, "Contents") + "q 300 0 0 8 60 605 cm /Im1 Do Q\n", Line(50, 720, "The chapter begins here.")));
        int annotated = pdf.IndexOf("/Resources << ", StringComparison.Ordinal);
        pdf = pdf.Remove(annotated, 14).Insert(annotated, "/Annots [<< /Type /Annot /Subtype /Link /Rect [50 600 400 618] /Border [0 0 0] /Dest [6 0 R /Fit] >>] /Resources << /XObject << /Im1 9 0 R >> ")
            .Replace("trailer\n", "9 0 obj\n<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /ASCIIHexDecode /Length 9 >>\nstream\n00FF00FF>\nendstream\nendobj\ntrailer\n")
            .Replace("/Size 8", "/Size 10");

        using WordprocessingDocument word = ToWordPackage(Encoding.ASCII.GetBytes(pdf));

        Body body = word.MainDocumentPart!.Document!.Body!;
        Hyperlink link = Assert.Single(body.Descendants<Hyperlink>());
        Assert.Contains(body.Descendants<BookmarkStart>(), bookmark => bookmark.Name!.Value == link.Anchor!.Value);
        // Word keeps the link of a picture on the drawing.
        var drawn = Assert.Single(link.Descendants<DocumentFormat.OpenXml.Drawing.HyperlinkOnClick>());
        Assert.Equal("#" + link.Anchor!.Value, word.MainDocumentPart.HyperlinkRelationships.Single(relationship => relationship.Id == drawn.Id!.Value).Uri.ToString());
    }

    [Fact]
    public void WordsWithATinyDeclaredSizeStayReadable() {
        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(Line(50, 720, "559", 0.01) + Line(70, 720, "Survivors, Executors, and Administrators", 8)));

        Assert.Contains("559", word.MainDocumentPart!.Document!.Body!.InnerText);
        Assert.All(word.MainDocumentPart.Document.Body.Descendants<Run>().SelectMany(static run => run.Descendants<FontSize>()), static size => Assert.Equal("16", size.Val!.Value));
    }

    [Fact]
    public void NarrowTableColumnsKeepTheirLongestWordOnOneLine() {
        int[] edges = { 10, 150, 178, 206 };
        string[][] rows = { new[] { "Support provided", "Aubrey", "Bailey" }, new[] { "Fair rental value of lodging", "$1,000", "$1,000" }, new[] { "Total support for both parents", "$4,100", "$4,700" } };
        var page = new StringBuilder("0 0 0 RG 0.5 w\n");
        for (int row = 0; row <= rows.Length; row++) page.Append("10 ").Append(720 - row * 20).Append(" m 206 ").Append(720 - row * 20).Append(" l S\n");
        foreach (int edge in edges) page.Append(edge).Append(" 720 m ").Append(edge).Append(" 660 l S\n");
        for (int row = 0; row < rows.Length; row++) {
            for (int column = 0; column < 3; column++) page.Append(Line(edges[column] + 1, 706 - row * 20, rows[row][column], 8));
        }
        string pdf = Encoding.ASCII.GetString(CreatePlainPages(page.ToString())).Replace("[0 0 612 792]", "[0 0 216 792]");

        using WordprocessingDocument word = ToWordPackage(Encoding.ASCII.GetBytes(pdf));

        Body body = word.MainDocumentPart!.Document!.Body!;
        SectionProperties section = body.Descendants<SectionProperties>().Last();
        double available = (section.GetFirstChild<PageSize>()!.Width!.Value - section.GetFirstChild<PageMargin>()!.Left!.Value - section.GetFirstChild<PageMargin>()!.Right!.Value) / 20D;
        TableCellWidth[] widths = body.Descendants<TableRow>().First().Descendants<TableCellWidth>().ToArray();
        Assert.Equal(3, widths.Length);
        // "Aubrey" and "$4,100" take 26 points at this size, and the cell margins 9 more.
        Assert.All(widths, width => Assert.True(double.Parse(width.Width!.Value!.TrimEnd('%'), CultureInfo.InvariantCulture) / 5000D * available >= 35D));
    }

    [Fact]
    public void LineThatJoinsAShortListWithTheNextColumnIsDivided() {
        string[] list = {
            "1. You had income tax withheld from your", "2. You made tax payments for the last year",
            "3. You qualify for the earned income credit.", "4. You qualify for the additional tax credit",
            "5. You qualify for the American tax credit"
        };
        string[] text = {
            "You must determine your filing status before", "you can determine whether you must file a tax",
            "return, your standard deduction and your tax.", "You also use your status to determine whether",
            "you are eligible to claim other deductions.", "Some taxpayers can choose between two of them", "and should compare the tax that each one gives.", "The rules for each status follow further below.",
            "There are five filing statuses that apply."
        };
        var page = new StringBuilder();
        for (int index = 0; index < list.Length; index++) page.Append(Line(50, 300 - index * 24, list[index], 8));
        // Only the last line shares its baseline with the list.
        for (int index = 0; index < text.Length - 1; index++) page.Append(Line(224, 306 - index * 12, text[index], 8));
        page.Append(Line(230, 204, text[text.Length - 1], 8));

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(page.ToString()));

        Assert.DoesNotContain(word.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>(), static paragraph =>
            paragraph.InnerText.Contains("American tax credit", StringComparison.Ordinal) && paragraph.InnerText.Contains("five filing", StringComparison.Ordinal));
    }

    [Fact]
    public void HeaderPiecesAtBothEdgesStayApart() {
        // The left piece is ordinary page text on the same line, as some producers write it.
        string[] pages = Enumerable.Range(1, 3).Select(static page => Line(50, 760, "Report 29") +
            "/Artifact << /Type /Pagination /Subtype /Header >> BDC " + Line(440, 760, "The Garden Guide") + "EMC\n" + Line(50, 600, "Body text of page " + page + ".")).ToArray();

        using WordprocessingDocument word = ToWordPackage(CreatePlainPages(pages));

        Assert.Contains(word.MainDocumentPart!.HeaderParts, static part => part.Header!.InnerText.Contains("The Garden Guide", StringComparison.Ordinal));
        Assert.DoesNotContain("The Garden Guide", word.MainDocumentPart.Document!.Body!.InnerText);
    }

    [Fact]
    public void LeftAndRightPagesKeepTheirOwnHeaders() {
        string[] subjects = { "Rivers", "Mountains", "Harbours", "Railways", "Forests", "Bridges" };
        string[] pages = Enumerable.Range(1, 6).Select(page => Line(50, 600, subjects[page - 1] + " fill this page.") +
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

    [Fact]
    public void LoneNumberAboveACountingPageNumberStaysText() {
        string body = Line(50, 500, "Body text of this page.");

        IReadOnlyList<PdfLogicalPage> pages = PdfDocument.Load(new MemoryStream(CreatePlainPages(
            body + Line(300, 30, "7"), Line(60, 765, "25") + body + Line(300, 30, "8") + Line(60, 60, "0"), body + Line(300, 30, "9")))).Read().Pages;

        Assert.Equal(new[] { "7", "8", "9" }, pages.SelectMany(static page => page.TextBlocks)
            .Where(static block => block.Kind is PdfLogicalElementKind.Header or PdfLogicalElementKind.Footer).Select(static block => block.Text));
    }

    [Fact]
    public void ChartScaleAtTheTopLeavesThePageNumberAtTheBottom() {
        string scale = string.Concat(new[] { "90", "60", "30" }.Select(static (value, index) => Line(60, 765 - index * 22, value)));

        PdfLogicalPage page = Assert.Single(PdfDocument.Load(new MemoryStream(CreatePlainPages(scale + Line(50, 500, "Body text of this page.") + Line(300, 30, "7")))).Read().Pages);

        Assert.Equal("7", Assert.Single(page.TextBlocks, static block => block.Kind is PdfLogicalElementKind.Header or PdfLogicalElementKind.Footer).Text);
    }

    [Theory]
    [InlineData("0.2 0.6 0.2", 0)]
    // Nothing tells the same numbers from a table without bars, or where white only covers the page.
    [InlineData("1 1 1", 1)]
    [InlineData(null, 1)]
    public void ValuesOverTheBarsOfAChartAreNoTable(string? barColor, int tables) {
        // Together with the scale, some of the values line up in rows and columns by chance.
        (double X, double Y, string Text)[] values = { (373, 315.7, "96"), (351.3, 313.6, "95"), (470.8, 311.5, "94"), (340.4, 307.3, "92"), (364.8, 307.3, "92"), (426.1, 306.2, "91.5") };
        var content = new StringBuilder();
        foreach ((double y, string label) in new[] { (321.9, "100"), (311.3, "95"), (300.9, "90"), (290.3, "85"), (279.8, "80"), (269.3, "75") }) content.Append(Line(label.Length > 2 ? 316.1 : 318.3, y, label, 3.9));
        foreach ((double x, double y, string text) in values) {
            if (barColor is not null) content.Append(FormattableString.Invariant($"{barColor} rg {x + text.Length * 0.8 - 2.5} 268 5 {y - 269.5} re f 0 g\n"));
            content.Append(Line(x, y, text, 3));
        }

        PdfLogicalPage page = Assert.Single(PdfDocument.Load(new MemoryStream(CreatePlainPages(content.ToString()))).Read().Pages);

        Assert.Equal(tables, page.Tables.Count);
    }

    [Fact]
    public void AFormLineThatEndsInLeaderDotsIsAnEntryOfItsOwn() {
        const string leaders = " . . . . . . . . . . . . . . . . . .";
        PdfLogicalPage page = Assert.Single(PdfDocument.Load(new MemoryStream(CreatePlainPages(
            Line(60, 600, "a Enter your total income" + leaders) + Line(60, 587, "b Subtract line 4 from the amount on line 8a and enter it") + Line(60, 574, "here and on line 10 of this worksheet" + leaders)))).Read().Pages);

        Assert.Equal(new[] { "a Enter", "b Subtr" }, page.Paragraphs.Select(static paragraph => paragraph.Text.Substring(0, 7)));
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
