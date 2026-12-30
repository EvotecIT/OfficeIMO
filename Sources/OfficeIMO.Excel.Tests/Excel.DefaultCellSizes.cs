using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using X = DocumentFormat.OpenXml.Spreadsheet;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Columns and rows without a size of their own, in images and PDF files and under the drawings on them.</summary>
public sealed class ExcelDefaultCellSizeTests {
    // Excel shows these columns 64 pixels wide.
    [Theory]
    [InlineData("Calibri", 11, 15)]
    [InlineData("Aptos Narrow", 11, 14.5)]
    [InlineData("Arial", 10, 12.75)]
    public void ColumnsAndRowsFollowTheFontAndTheSheet(string font, double size, double rowHeight) {
        using ExcelDocument document = Workbook(font, size, rowHeight);

        ExcelRangeVisualInfo image = document.Sheets[0].Range("A1:C3").CreateVisualSnapshot(new ExcelImageExportOptions());

        Assert.All(image.Columns, column => Assert.Equal(64D, column.Width));
        Assert.All(image.Rows, row => Assert.Equal(rowHeight * 96D / 72D, row.Height, 6));
    }

    [Theory]
    [InlineData("Aptos", 11)]
    [InlineData("Arial", 20)]
    public void ADrawingFarToTheRightStaysOnItsCell(string font, double size) {
        using ExcelDocument document = Workbook(font, size, 22.5);
        ExcelSheet sheet = document.Sheets[0];
        ExcelShape first = sheet.AddShape("A1:B2", new ExcelShapeOptions { Name = "First" });
        ExcelShape last = sheet.AddShape("Z30:AA31", new ExcelShapeOptions { Name = "Last" });
        sheet.GroupShapes(new ExcelDrawingObject[] { first, last }, "Both");

        ExcelRangeVisualInfo image = sheet.Range("A1:AB35").CreateVisualSnapshot(new ExcelImageExportOptions());

        ExcelVisualDrawingObject shape = image.DrawingObjects.Single(item => item.Name == "Last");
        Assert.Equal(image.Columns.Single(column => column.Index == 26).X, shape.X, 0);
        Assert.InRange(shape.Y - image.Rows.Single(row => row.Index == 30).Y, -1D, 1D);
    }

    // Excel for Mac stores a base width of ten characters: 80 pixels with digits of seven, the width used for a missing font.
    [Fact]
    public void ImagesAndPdfFilesUseTheBaseWidthWithoutTheFont() {
        using ExcelDocument document = Workbook("Missing Font 28b06c8d", 11, 16, baseWidth: 10);

        Assert.Equal(80D, document.Sheets[0].Range("A1:B2").CreateVisualSnapshot(new ExcelImageExportOptions()).Columns[0].Width);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions()).ToBytes());
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(60D, letters.Single(letter => letter.Value == "R").StartBaseLine.X - letters.Single(letter => letter.Value == "L").StartBaseLine.X, 1);
    }

    [Fact]
    public void ASizeChosenForTheImageMovesCellsAndDrawingsTogether() {
        using ExcelDocument document = Workbook("Calibri", 11, 15);
        ExcelSheet sheet = document.Sheets[0];
        sheet.AddShape("H10:I11", new ExcelShapeOptions { Name = "Shape" });

        ExcelRangeVisualInfo image = sheet.Range("A1:J12").CreateVisualSnapshot(new ExcelImageExportOptions {
            DefaultColumnWidth = OfficeLength.Pixels(90), DefaultRowHeight = OfficeLength.Pixels(30)
        });

        ExcelVisualDrawingObject shape = Assert.Single(image.DrawingObjects);
        Assert.Equal((7 * 90D, 9 * 30D, 180D, 60D), (shape.X, shape.Y, shape.Width, shape.Height));
    }

    private static ExcelDocument Workbook(string font, double size, double rowHeight, uint? baseWidth = null) {
        var stream = new MemoryStream();
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.CellValue(1, 1, "L");
            sheet.CellValue(1, 2, "R");
            created.Save(stream);
        }
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
            X.Font first = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.Elements<X.Font>().First();
            first.RemoveAllChildren();
            first.Append(new X.FontSize { Val = size }, new X.FontName { Val = font });
            X.Worksheet worksheet = package.WorkbookPart.WorksheetParts.Single().Worksheet!;
            worksheet.RemoveAllChildren<X.SheetFormatProperties>();
            var format = new X.SheetFormatProperties { DefaultRowHeight = rowHeight };
            if (baseWidth is uint characters) format.BaseColumnWidth = characters;
            worksheet.InsertBefore(format, worksheet.GetFirstChild<X.SheetData>());
        }
        stream.Position = 0;
        return ExcelDocument.Load(stream);
    }
}
