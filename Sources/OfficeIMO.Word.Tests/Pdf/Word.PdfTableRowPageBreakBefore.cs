using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word starts a later table row on a new page when the first paragraph of the row's first cell has
    // page-break-before, set directly or by its style, with content controls looked through. The setting on
    // another cell's paragraph, or on a later paragraph of the first cell, moves nothing. Each case matches the
    // pages Word gives the rows.
    [Theory]
    [InlineData("direct", 1)]
    [InlineData("style", 1)]
    [InlineData("style-direct-off", 0)]
    [InlineData("paragraph-content-control", 1)]
    [InlineData("cell-content-control", 1)]
    [InlineData("second-cell", 0)]
    [InlineData("second-paragraph", 0)]
    [InlineData("last-row", 2)]
    public void SaveAsPdf_TableLaterRowPageBreakBeforeStartsTheRowOnANewPage(string source, int breakRow) {
        using WordDocument document = WordDocument.Create();
        const string styleId = "TableRowBreakBefore";
        if (source.StartsWith("style", StringComparison.Ordinal)) {
            WordPartXml.EditStyles(document, _ => _.Append(
                new Style(new StyleName { Val = styleId },
                    new BasedOn { Val = "Normal" },
                    new StyleParagraphProperties(new PageBreakBefore())) {
                    Type = StyleValues.Paragraph, StyleId = styleId, CustomStyle = true
                }));
        }

        document.AddParagraph("IntroMarker");
        WordTable table = AddRowBreakTable(document, 3);
        int row = source == "last-row" ? 2 : 1;
        WordTableCell firstCell = table.Rows[row].Cells[0];
        switch (source) {
            case "style":
                firstCell.Paragraphs[0].StyleId(styleId);
                break;
            case "style-direct-off":
                firstCell.Paragraphs[0].StyleId(styleId);
                firstCell.Paragraphs[0].PageBreakBeforeOverride = false;
                break;
            case "second-cell":
                table.Rows[row].Cells[1].Paragraphs[0].PageBreakBeforeOverride = true;
                break;
            case "second-paragraph":
                firstCell.AddParagraph("SecondParagraphMarker").PageBreakBeforeOverride = true;
                break;
            default:
                firstCell.Paragraphs[0].PageBreakBeforeOverride = true;
                break;
        }

        if (source == "paragraph-content-control") {
            WordPartXml.EditBody(document, _ => {
                Paragraph paragraph = _.Descendants<TableRow>().ElementAt(row).Descendants<TableCell>().First().Elements<Paragraph>().First();
                var control = new SdtBlock(new SdtProperties(new SdtId { Val = 1 }), new SdtContentBlock());
                paragraph.InsertBeforeSelf(control);
                paragraph.Remove();
                control.SdtContentBlock!.Append(paragraph);
            });
        } else if (source == "cell-content-control") {
            WordPartXml.EditBody(document, _ => {
                TableCell cell = _.Descendants<TableRow>().ElementAt(row).Elements<TableCell>().First();
                var control = new SdtCell(new SdtProperties(new SdtId { Val = 1 }), new SdtContentCell());
                cell.InsertBeforeSelf(control);
                cell.Remove();
                control.SdtContentCell!.Append(cell);
            });
        }

        using PdfPigDocument pdf = OpenRowBreakPdf(document);
        AssertRowPages(pdf, 3, breakRow == 0 ? Array.Empty<int>() : new[] { breakRow });
    }

    // Each flagged row starts its own page.
    [Fact]
    public void SaveAsPdf_TableConsecutiveRowPageBreaksEachStartAPage() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("IntroMarker");
        WordTable table = AddRowBreakTable(document, 4);
        table.Rows[1].Cells[0].Paragraphs[0].PageBreakBeforeOverride = true;
        table.Rows[2].Cells[0].Paragraphs[0].PageBreakBeforeOverride = true;

        using PdfPigDocument pdf = OpenRowBreakPdf(document);
        AssertRowPages(pdf, 4, new[] { 1, 2 });
    }

    [Fact]
    public void SaveAsPdf_TableRowPageBreakBeforeKeepsTheBreaksOfTheDefaultTableStyle() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("IntroMarker");
        WordTable table = AddRowBreakTable(document, 4);
        // A table without a Word style takes the caller's default style.
        table.Edit(tableXml => tableXml.TableProperties!.TableStyle?.Remove());
        table.Rows[1].Cells[0].Paragraphs[0].PageBreakBeforeOverride = true;

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions {
                DefaultTableStyle = new OfficeIMO.Pdf.PdfTableStyle { RowPageBreakBefore = new[] { false, false, true } }
            }
        }).ToBytes());
        AssertRowPages(pdf, 4, new[] { 1, 2 });
    }

    // Word repeats header rows on the page a page-break-before row starts.
    [Fact]
    public void SaveAsPdf_TableRowPageBreakBeforeRepeatsHeaderRows() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("IntroMarker");
        WordTable table = AddRowBreakTable(document, 4);
        table.RepeatHeaderRowAtTheTopOfEachPage = true;
        table.Rows[2].Cells[0].Paragraphs[0].PageBreakBeforeOverride = true;

        using PdfPigDocument pdf = OpenRowBreakPdf(document);
        Assert.Equal(2, pdf.NumberOfPages);
        string second = pdf.GetPage(2).Text;
        Assert.Contains("Row0Cell0Marker", second);
        Assert.DoesNotContain("Row1Cell0Marker", second);
        Assert.Contains("Row2Cell0Marker", second);
        Assert.Contains("Row3Cell1Marker", second);
        Assert.DoesNotContain("Row2Cell0Marker", pdf.GetPage(1).Text);
    }

    // A table holding a nested table lays out through contained cell flow, which honours the break too.
    [Fact]
    public void SaveAsPdf_TableWithNestedTableRowPageBreakBeforeStartsTheRowOnANewPage() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("IntroMarker");
        WordTable table = AddRowBreakTable(document, 3);
        WordTable nested = table.Rows[0].Cells[1].AddTable(1, 1, WordTableStyle.TableGrid);
        nested.Rows[0].Cells[0].Paragraphs[0].Text = "NestedMarker";
        table.Rows[1].Cells[0].Paragraphs[0].PageBreakBeforeOverride = true;

        using PdfPigDocument pdf = OpenRowBreakPdf(document);
        AssertRowPages(pdf, 3, new[] { 1 });
        Assert.Contains("NestedMarker", pdf.GetPage(1).Text);
    }

    // Headers have no pages to break, so a header table's later row stays with the rest.
    [Fact]
    public void SaveAsPdf_HeaderTableLaterRowPageBreakBeforeAddsNoPage() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.PageSetup.Header.AddTable(2, 1, WordTableStyle.TableGrid);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "HeaderRow0Marker";
        table.Rows[1].Cells[0].Paragraphs[0].Text = "HeaderRow1Marker";
        table.Rows[1].Cells[0].Paragraphs[0].PageBreakBeforeOverride = true;
        document.AddParagraph("BodyMarker");

        using PdfPigDocument pdf = OpenRowBreakPdf(document);
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains("HeaderRow1Marker", pdf.GetPage(1).Text);
        Assert.Contains("BodyMarker", pdf.GetPage(1).Text);
    }

    private static WordTable AddRowBreakTable(WordDocument document, int rows) {
        WordTable table = document.AddTable(rows, 2, WordTableStyle.TableGrid);
        for (int row = 0; row < rows; row++) {
            for (int column = 0; column < 2; column++) {
                table.Rows[row].Cells[column].Paragraphs[0].Text = $"Row{row}Cell{column}Marker";
            }
        }

        return table;
    }

    private static PdfPigDocument OpenRowBreakPdf(WordDocument document) =>
        PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Helvetica" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));

    // Rows before the first break sit on page 1 with the intro; each break row starts the next page.
    private static void AssertRowPages(PdfPigDocument pdf, int rows, int[] breakRows) {
        Assert.Equal(breakRows.Length + 1, pdf.NumberOfPages);
        Assert.Contains("IntroMarker", pdf.GetPage(1).Text);
        int page = 1;
        for (int row = 0; row < rows; row++) {
            if (breakRows.Contains(row)) page++;
            for (int number = 1; number <= pdf.NumberOfPages; number++) {
                bool expected = number == page;
                Assert.True(expected == pdf.GetPage(number).Text.Contains($"Row{row}Cell1Marker"),
                    $"Row {row} expected on page {page}; checking page {number}.");
            }
        }
    }
}
