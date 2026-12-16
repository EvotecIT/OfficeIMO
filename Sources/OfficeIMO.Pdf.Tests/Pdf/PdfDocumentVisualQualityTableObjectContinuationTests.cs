using System.Text.RegularExpressions;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentVisualQualityTests {
    [Theory]
    [InlineData(false, false, 2)]
    [InlineData(true, false, 2)]
    [InlineData(false, true, 2)]
    [InlineData(true, true, 2)]
    [InlineData(false, false, 3)]
    [InlineData(true, false, 3)]
    [InlineData(false, true, 3)]
    [InlineData(true, true, 3)]
    public void Table_RequiredRowHeightMovesIntactWhenOnlyItsTextFitsRemainingSpace(bool inColumn, bool fixedHeight, int lineCount) {
        using var pdf = PdfPigDocument.Open(CreateTableWithRequiredRowHeight(inColumn, fixedHeight, lineCount));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("BeforeTable", pdf.GetPage(1).Text);
        Assert.DoesNotContain("Unique", pdf.GetPage(1).Text);
        for (int line = 1; line <= lineCount; line++) Assert.Contains("Unique" + line.ToString("D2"), pdf.GetPage(2).Text);
    }

    private static byte[] CreateTableWithRequiredRowHeight(bool inColumn, bool fixedHeight, int lineCount) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(210)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
        }, DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0; style.RepeatHeaderRowCount = 0;
        style.MinimumBodyRowsOnFirstPage = 0; style.MinimumBodyRowsOnLastPage = 0;
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0); style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0); style.CellSpacing = global::OfficeIMO.OfficeLength.Points(0);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2); style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0); style.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0); style.CellSpacing = global::OfficeIMO.OfficeLength.Points(0);
        if (fixedHeight) style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { null, global::OfficeIMO.OfficeLength.Points(100) };
        else style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { null, global::OfficeIMO.OfficeLength.Points(100) };
        var rows = new[] { new[] { "Filler" }, new[] { string.Join("\n", Enumerable.Range(1, lineCount).Select(line => "Unique" + line.ToString("D2"))) } };
        var document = PdfDocument.Create(options);
        if (inColumn) document.Compose(compose => compose.Page(page => page.Content(content =>
            content.Row(row => row.PercentColumn(100, column => column.Paragraph(p => p.AddText("BeforeTable")).Spacer(global::OfficeIMO.OfficeLength.Points(55)).Table(rows, new PdfTableOptions { Style = style }))))));
        else document.Paragraph(p => p.AddText("BeforeTable")).Spacer(55).Table(rows, style: style);
        return document.ToBytes();
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Table_RowHeightRequirementCannotOverflowItsContinuationFrame(bool inColumn) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        } };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 0; style.RepeatHeaderRowCount = 0; style.MinRowHeight = global::OfficeIMO.OfficeLength.Points(141);
        var document = PdfDocument.Create(options);
        var rows = new[] { new[] { "Required row height" } };
        if (inColumn) document.Compose(compose => compose.Page(page => page.Content(content =>
            content.Row(row => row.PercentColumn(100, column => column.Table(rows, new PdfTableOptions { Style = style }))))));
        else document.Table(rows, style: style);
        ArgumentException error = Assert.Throws<ArgumentException>(() => document.ToBytes());
        Assert.Contains("row height requirement", error.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Table_PartiallyRenderedRowDoesNotRestartOnItsContinuationPage(bool inColumn) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(210)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
        }, DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 1; style.RepeatHeaderRowCount = 1;
        style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2);
        style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        var rows = new[] { new[] { "Heading" }, new[] { string.Join("\n", Enumerable.Range(1, 11).Select(line => "Unique" + line.ToString("D2"))) } };
        var document = PdfDocument.Create(options);
        if (inColumn) document.Compose(compose => compose.Page(page => page.Content(content =>
            content.Row(row => row.PercentColumn(100, column => column.Spacer(global::OfficeIMO.OfficeLength.Points(50)).Table(rows, new PdfTableOptions { Style = style }))))));
        else document.Spacer(50).Table(rows, style: style);
        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Unique01", pdf.GetPage(1).Text);
        Assert.Contains("Unique11", pdf.GetPage(2).Text);
        string text = string.Join(" ", pdf.GetPages().Select(page => page.Text));
        for (int line = 1; line <= 11; line++) Assert.Single(Regex.Matches(text, "Unique" + line.ToString("D2")));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Table_ContinuationHeadersMeasureRemainingContentAfterFirstSegmentImage(bool inColumn) {
        byte[] bytes = CreateTableWithFirstSegmentImage(inColumn);
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.True(pdf.NumberOfPages >= 3);
        Assert.Contains("Heading", pdf.GetPage(1).Text);
        Assert.DoesNotContain("Heading", pdf.GetPage(2).Text);
        Assert.Equal(1, pdf.GetPage(2).NumberOfImages);
        for (int pageNumber = 3; pageNumber <= pdf.NumberOfPages; pageNumber++) {
            Assert.Contains("Heading", pdf.GetPage(pageNumber).Text);
            Assert.Equal(0, pdf.GetPage(pageNumber).NumberOfImages);
        }
        foreach (var page in pdf.GetPages()) {
            Assert.All(page.Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)),
                letter => Assert.InRange(letter.StartBaseLine.Y, 18, 160));
        }
        string text = string.Join(" ", pdf.GetPages().Select(page => page.Text));
        for (int line = 1; line <= 45; line++) Assert.Contains("Line" + line.ToString("D2"), text);
    }

    private static byte[] CreateTableWithFirstSegmentImage(bool inColumn) {
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(180)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
        }, DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(9) };
        var style = PdfTableStyles.Minimal();
        style.HeaderRowCount = 1; style.RepeatHeaderRowCount = 1;
        style.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2); style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(60), null };
        var cells = new[] {
            new[] { new PdfTableCell("Heading"), new PdfTableCell("Description") },
            new[] { PdfTableCell.WithImages("", new[] { new PdfTableCellImage(CreateMinimalRgbPng(), global::OfficeIMO.OfficeLength.Points(30), global::OfficeIMO.OfficeLength.Points(130)) }),
                new PdfTableCell(string.Join("\n", Enumerable.Range(1, 45).Select(line => "Line" + line.ToString("D2")))) }
        };
        var document = PdfDocument.Create(options);
        if (inColumn) document.Compose(compose => compose.Page(page => page.Content(content =>
            content.Row(row => row.PercentColumn(100, column => column.Table(cells, new PdfTableOptions { Style = style }))))));
        else document.Table(cells, style: style);
        return document.ToBytes();
    }
}
