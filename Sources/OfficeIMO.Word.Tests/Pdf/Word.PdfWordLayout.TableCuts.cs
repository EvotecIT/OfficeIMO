using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Merged cells and repeated headers of tables that go on over the page, and text boxes in the lines of a cell.
public sealed partial class WordPdfWordLayoutTests {
    private const string MergeStart = "<w:vMerge w:val=\"restart\"/>";

    private static string Nested(params string[] rows) => Table(80D, string.Concat(rows.Select(text => Row(Cell(80D, Exact(text, 20D)))))) + "<w:p/>";

    private static string AsHeader(string row) => row.Replace("<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>");

    private static string LineBox(double width, double height, string paragraphs, string shape = "", string body = "") => Inline(0D,
        "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr txBox=\"1\"/><wps:spPr>" +
        $"<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{shape}</wps:spPr>" +
        $"<wps:txbx><w:txbxContent>{paragraphs}</w:txbxContent></wps:txbx><wps:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\">{body}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic>",
        width, height);

    private static byte[] RenderTagged(string body, string? header = null) {
        using WordDocument document = Load(body, header);
        return document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false, PdfOptions = new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers }
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
    }

    // The text of a merged cell fills its part of the page and goes on beside the rows of the next page, once each, in plain
    // tables and in tables that hold other tables.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_MergedCellGoesOnBesideTheRowsOfTheNextPage(bool nested) {
        string rows = string.Concat(Enumerable.Range(1, 12).Select(row => Row(
            Cell(100D, row == 1 ? Lines("M", 20) : "<w:p/>", row == 1 ? MergeStart : "<w:vMerge/>") +
            Cell(200D, nested && row == 1 ? Exact("R1", 20D) + Nested("N1") : Exact("R" + row, 20D)), 40D)));
        byte[] bytes = RenderTagged(Exact("TOP", 500D) + Table(300D, rows) + Exact("END", 20D));
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Page first = pdf.GetPage(1), second = pdf.GetPage(2);
        string[] Merged(Page page) => page.GetWords().Select(word => word.Text).Where(text => text[0] == 'M').ToArray();
        string[] start = Merged(first), rest = Merged(second);
        Assert.Equal(Enumerable.Range(1, 20).Select(line => "M" + line), start.Concat(rest));
        Assert.InRange(start.Length, 10, 14);
        // The text goes on level with the first row of the page.
        string row = second.GetWords().First(word => word.Text[0] == 'R').Text;
        Assert.Equal(Baseline(second, row), Baseline(second, rest[0]), 0.6D);
        // Each row has its two cells, or the merged one of the row above and its own.
        IReadOnlyList<PdfStructureElementInfo> elements = PdfInspector.Inspect(bytes).TaggedContent!.StructureElements;
        int[] cells = elements.Where(element => element.StructureType is "TD" or "TH").Select(element => element.ObjectNumber).ToArray();
        // The part of the table on each page is a table of its own.
        int[] tables = elements.Where(element => element.StructureType == "Table" && !cells.Contains(element.ParentObjectNumber ?? 0)).Select(element => element.ObjectNumber).ToArray();
        int[] tableRows = elements.Where(element => element.StructureType == "TR" && tables.Contains(element.ParentObjectNumber ?? 0)).Select(element => element.ObjectNumber).ToArray();
        Assert.Equal(12, tableRows.Length);
        Assert.Equal(new[] { 1, 2 }, tableRows.Select(parent => elements.Count(element => element.ParentObjectNumber == parent)).Distinct().OrderBy(count => count));
    }

    // Short text in the middle of a merged cell stays whole on the page where the cell starts.
    [Fact]
    public void SaveAsPdf_ShortCenteredTextOfAMergedCellStaysOnTheFirstPage() {
        string rows = string.Concat(Enumerable.Range(1, 12).Select(row => Row(
            Cell(100D, row == 1 ? Lines("M", 2) : "<w:p/>", (row == 1 ? MergeStart : "<w:vMerge/>") + "<w:vAlign w:val=\"center\"/>") +
            Cell(200D, Exact("R" + row, 20D)), 40D)));
        using PdfPigDocument pdf = Render(Exact("TOP", 500D) + Table(300D, rows));
        Assert.Equal((1, 1), (PageOf(pdf, "M1"), PageOf(pdf, "M2")));
        Assert.True(Baseline(pdf.GetPage(1), "M1") < Baseline(pdf.GetPage(1), "R2"));
    }

    // The repeated header stays with the first part of a row that holds a table. A header row of the inner table is not repeated.
    [Fact]
    public void SaveAsPdf_RepeatedHeaderStaysWithTheStartOfARowThatHoldsATable() {
        string inner = Nested(Enumerable.Range(1, 20).Select(row => "N" + row).ToArray());
        inner = inner.Insert(inner.IndexOf("<w:tr>", StringComparison.Ordinal) + "<w:tr>".Length, "<w:trPr><w:tblHeader/></w:trPr>");
        string rows = AsHeader(Row(Cell(300D, Exact("HEAD", 20D)))) + Row(Cell(300D, inner));
        using PdfPigDocument pdf = Render(Exact("TOP", 600D) + Table(300D, rows));
        string[] first = pdf.GetPage(1).GetWords().Select(word => word.Text).ToArray(), second = pdf.GetPage(2).GetWords().Select(word => word.Text).ToArray();
        Assert.Equal(new[] { "TOP", "HEAD", "N1" }, first.Take(3));
        Assert.Equal("HEAD", second[0]);
        Assert.Equal(Enumerable.Range(1, 20).Select(row => "N" + row), first.Skip(2).Concat(second.Skip(1)));
    }

    // A text box in the line of a cell keeps its size, fill and paragraphs, and the row is as high as the box.
    [Fact]
    public void SaveAsPdf_TextBoxInTheLineOfACellKeepsItsParagraphsFillAndSize() {
        string box = LineBox(80D, 60D, Exact("ONE", 20D) + Exact("TWO", 20D), "<a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill>");
        byte[] bytes = RenderTagged(Table(300D, Row(Cell(200D, Paragraph("AFTER", 240, box)) + Cell(100D, Exact("SIDE", 20D)))) + Exact("END", 20D));
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Page page = pdf.GetPage(1);
        PdfRectangle fill = Assert.Single(Painted(pdf, 1, 0D, 1D, 0D));
        Assert.Equal((80D, 60D), (Math.Round(fill.Width), Math.Round(fill.Height)));
        Assert.Equal(20D, Baseline(page, "ONE") - Baseline(page, "TWO"), 0.6D);
        Assert.Equal(fill.Bottom, Baseline(page, "AFTER"), 0.6D);
        Assert.True(Baseline(page, "END") < fill.Bottom);
        // Both paragraphs belong to the cell.
        IReadOnlyList<PdfStructureElementInfo> elements = PdfInspector.Inspect(bytes).TaggedContent!.StructureElements;
        int cell = elements.First(element => element.StructureType is "TD" or "TH").ObjectNumber;
        Assert.Equal(2, elements.Count(element => element.StructureType == "P" && element.ParentObjectNumber == cell));
    }

    // A box that grows with its text makes the row higher. Text below a box of fixed size is not seen, but stays in the PDF.
    [Theory]
    [InlineData("<a:spAutoFit/>", 160D)]
    [InlineData("<a:noAutofit/>", 40D)]
    public void SaveAsPdf_TextBoxInTheLineOfACellGrowsOnlyWhenItResizesToItsText(string fit, double height) {
        string box = LineBox(80D, 40D, Lines("B", 8), body: fit);
        using PdfPigDocument pdf = Render(Table(300D, Row(Cell(300D, Paragraph(null, 240, box)))) + Exact("END", 20D));
        using PdfPigDocument empty = Render(Table(300D, Row(Cell(300D, Exact("", 20D)))) + Exact("END", 20D));
        // The end can lie over the hidden text.
        static double End(PdfPigDocument document) => document.GetPage(1).Letters.Last(letter => letter.Value == "D").StartBaseLine.Y;
        Assert.InRange(End(empty) - End(pdf) + 20D, height, height + 5D);
        Assert.Equal(string.Concat(Enumerable.Range(1, 8).Select(line => "B" + line)) + "END", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)));
    }

    // The corners of a rounded box that grows with its text get rounder, and an ellipse gets steeper. The text stays inside the final shape.
    [Theory]
    [InlineData("roundRect")]
    [InlineData("ellipse")]
    public void SaveAsPdf_RoundTextBoxInTheLineOfACellGrowsUntilItsTextFitsInside(string shape) {
        string box = LineBox(80D, 40D, string.Concat(Enumerable.Range(1, 8).Select(line => Exact("B" + line, 20D).Replace("</w:pPr>", "<w:jc w:val=\"right\"/></w:pPr>"))),
            "<a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill>", "<a:spAutoFit/>").Replace("prst=\"rect\"", "prst=\"" + shape + "\"");
        using PdfPigDocument pdf = Render(Table(300D, Row(Cell(300D, Paragraph(null, 240, box)))));
        PdfRectangle fill = Assert.Single(Painted(pdf, 1, 0D, 1D, 0D));
        // The text rectangle of a rounded box is inset by a part of its corner radius, and that of an ellipse by a part of its size.
        bool round = shape == "roundRect";
        double side = 80D * (round ? 0.16667D * 0.29289D : 0.146447D);
        Assert.Equal(round ? 160D + 2D * side : 160D / (1D - 2D * 0.146447D), fill.Height, 0.5D);
        var words = pdf.GetPage(1).GetWords().ToArray();
        Assert.Equal(Enumerable.Range(1, 8).Select(line => "B" + line), words.Select(word => word.Text));
        Assert.All(words, word => Assert.Equal(fill.Right - side, word.Letters.Last().EndBaseLine.X, 0.5D));
    }

    // The title of a content control is the name that a screen reader says for its field.
    [Fact]
    public void SaveAsPdf_TitleOfAContentControlNamesItsField() {
        string Control(string title) => $"<w:p><w:sdt><w:sdtPr><w:alias w:val=\"{title}\"/><w:dropDownList><w:listItem w:displayText=\"Red\" w:value=\"r\"/></w:dropDownList></w:sdtPr>" +
            "<w:sdtContent><w:r><w:t>Red</w:t></w:r></w:sdtContent></w:sdt></w:p>";
        byte[] bytes = RenderBytes(Control("Body colour") + Table(200D, Row(Cell(200D, Control("Cell colour")))));
        Assert.Equal(new[] { "Body colour", "Cell colour" }, PdfInspector.Inspect(bytes).FormFields.Select(field => field.AlternateName).OrderBy(name => name));
    }
}
