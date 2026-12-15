using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelPdfTextFormattingTests {
    [Fact]
    public void NativeCellFormattingProjectsToTypedPdfRuns() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Text").Cell(1, 1)
            .Value("Styled")
            .Bold()
            .Italic()
            .UnderlineStyle(OfficeTextDecorationStyle.Double)
            .Strikethrough()
            .Superscript()
            .FontFamily("Aptos")
            .FontSize(global::OfficeIMO.OfficeLength.Points(14))
            .FontColor(global::OfficeIMO.OfficeColor.Parse("336699"));

        PdfCore.PdfDocument pdf = document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable
        });
        PdfCore.PageBlock page = Assert.IsType<PdfCore.PageBlock>(Assert.Single(pdf.Blocks));
        PdfCore.TableBlock table = Assert.Single(page.Blocks.OfType<PdfCore.TableBlock>());
        PdfCore.PdfTextRun run = Assert.Single(table.Cells[0][0].Runs);

        Assert.Equal("Styled", run.Text);
        Assert.True(run.Bold);
        Assert.True(run.Italic);
        Assert.Equal(OfficeTextDecorationStyle.Double, run.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Single, run.StrikethroughStyle);
        Assert.Equal(global::OfficeIMO.OfficeTextBaseline.Superscript, run.Baseline);
        Assert.Equal(global::OfficeIMO.OfficeColor.FromRgb(51, 102, 153), run.Color);
        Assert.Equal("Aptos", run.FontFamily);
        Assert.Equal(14D, (run.FontSize?.ToPoints()));
    }
}
