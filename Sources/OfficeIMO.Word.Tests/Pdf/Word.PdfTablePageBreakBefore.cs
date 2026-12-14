using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word starts a table on a new page when the first paragraph of its first row's first cell has
    // page-break-before, set directly or by its style, with content controls looked through. The setting on
    // another cell's paragraph, or on a later paragraph of the first cell, moves nothing, and the break wins over
    // keep-with-next on the paragraph before the table. Each case matches the page Word gives the table.
    [Theory]
    [InlineData("direct", true)]
    [InlineData("style", true)]
    [InlineData("style-direct-off", false)]
    [InlineData("paragraph-content-control", true)]
    [InlineData("cell-content-control", true)]
    [InlineData("intro-keep-with-next", true)]
    [InlineData("floating", true)]
    [InlineData("second-cell", false)]
    [InlineData("second-paragraph", false)]
    public void SaveAsPdf_TableFirstRowPageBreakBeforeStartsTheTableOnANewPage(string source, bool newPage) {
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

        WordParagraph intro = document.AddParagraph("IntroMarker");
        WordTable table = document.AddTable(3, 2, WordTableStyle.TableGrid);
        for (int row = 0; row < 3; row++) {
            for (int column = 0; column < 2; column++) {
                table.Rows[row].Cells[column].Paragraphs[0].Text = $"Row{row}Cell{column}Marker";
            }
        }

        WordTableCell firstCell = table.Rows[0].Cells[0];
        switch (source) {
            case "style":
                firstCell.Paragraphs[0].StyleId(styleId);
                break;
            case "style-direct-off":
                firstCell.Paragraphs[0].StyleId(styleId);
                firstCell.Paragraphs[0].PageBreakBeforeOverride = false;
                break;
            case "second-cell":
                table.Rows[0].Cells[1].Paragraphs[0].PageBreakBeforeOverride = true;
                break;
            case "second-paragraph":
                firstCell.AddParagraph("SecondParagraphMarker").PageBreakBeforeOverride = true;
                break;
            case "intro-keep-with-next":
                intro.KeepWithNextOverride = true;
                firstCell.Paragraphs[0].PageBreakBeforeOverride = true;
                break;
            default:
                firstCell.Paragraphs[0].PageBreakBeforeOverride = true;
                break;
        }

        if (source == "paragraph-content-control") {
            WordPartXml.EditBody(document, _ => {
                Paragraph paragraph = _.Descendants<TableCell>().First().Elements<Paragraph>().First();
                var control = new SdtBlock(new SdtProperties(new SdtId { Val = 1 }), new SdtContentBlock());
                paragraph.InsertBeforeSelf(control);
                paragraph.Remove();
                control.SdtContentBlock!.Append(paragraph);
            });
        } else if (source == "floating") {
            // Schema order puts the position right after the table style.
            WordPartXml.EditBody(document, _ => _.Descendants<TableProperties>().First().TableStyle!.InsertAfterSelf(new TablePositionProperties {
                LeftFromText = 180, RightFromText = 180, VerticalAnchor = VerticalAnchorValues.Text, TablePositionY = 1
            }));
        } else if (source == "cell-content-control") {
            WordPartXml.EditBody(document, _ => {
                TableCell cell = _.Descendants<TableCell>().First();
                var control = new SdtCell(new SdtProperties(new SdtId { Val = 1 }), new SdtContentCell());
                cell.InsertBeforeSelf(control);
                cell.Remove();
                control.SdtContentCell!.Append(cell);
            });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Helvetica" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        int tablePage = newPage ? 2 : 1;
        Assert.Equal(tablePage, pdf.NumberOfPages);
        Assert.Contains("IntroMarker", pdf.GetPage(1).Text);
        Assert.Contains("Row0Cell0Marker", pdf.GetPage(tablePage).Text);
        Assert.Contains("Row2Cell1Marker", pdf.GetPage(tablePage).Text);
    }

    // A table that already starts a page gets no blank page in front of it, as in Word.
    [Fact]
    public void SaveAsPdf_TableFirstRowPageBreakBeforeAtThePageTopAddsNoPage() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "FirstRowMarker";
        table.Rows[0].Cells[0].Paragraphs[0].PageBreakBeforeOverride = true;
        table.Rows[1].Cells[0].Paragraphs[0].Text = "SecondRowMarker";

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Helvetica" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains("FirstRowMarker", pdf.GetPage(1).Text);
    }

    // Headers have no pages to break, so a header table's page break moves nothing.
    [Fact]
    public void SaveAsPdf_HeaderTableFirstRowPageBreakBeforeAddsNoPage() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.PageSetup.Header.AddTable(1, 1, WordTableStyle.TableGrid);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "HeaderRowMarker";
        table.Rows[0].Cells[0].Paragraphs[0].PageBreakBeforeOverride = true;
        document.AddParagraph("BodyMarker");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { FontFamily = "Helvetica" }
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains("HeaderRowMarker", pdf.GetPage(1).Text);
        Assert.Contains("BodyMarker", pdf.GetPage(1).Text);
    }
}
