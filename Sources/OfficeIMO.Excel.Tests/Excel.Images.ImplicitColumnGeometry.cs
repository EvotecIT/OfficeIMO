using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using X = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class ExcelImageExportTests {
        [Theory]
        [InlineData(0U, null, 192)]
        [InlineData(1U, null, 48)]
        [InlineData(8U, null, 192)]
        [InlineData(9U, null, 216)]
        [InlineData(12U, null, 288)]
        [InlineData(15U, null, 336)]
        [InlineData(12U, 13D, 273)]
        public void ExcelImage_RangeUsesImplicitColumnGeometryBeforeAndAfterSave(uint baseWidth, double? storedWidth, int expectedPixels) {
            using ExcelDocument created = ExcelDocument.Create();
            created.AddSheet("ImplicitWidth").DefaultRowHeight(ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(15D)));
            using ExcelDocument document = ImageExportEditPackage(created, "ImplicitWidth", (workbook, worksheet) => {
                SetMissingGridFont(workbook);
                X.SheetFormatProperties format = worksheet.GetFirstChild<X.SheetFormatProperties>()!;
                format.BaseColumnWidth = baseWidth;
                format.DefaultColumnWidth = storedWidth.HasValue ? new DocumentFormat.OpenXml.DoubleValue(storedWidth.Value) : null;
            });
            ExcelSheet sheet = document.Sheets[0];

            ExcelImage image = sheet.AddImage("A1:C2", OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.SteelBlue)));
            Assert.Equal(expectedPixels, image.Width.ToPixels());
            Assert.Equal((double)expectedPixels, sheet.Range("A1:C2").CreateVisualSnapshot().Columns.Sum(column => column.Width));
            byte[] package = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx });
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(package));
            Assert.Equal(expectedPixels, reopened.Sheets[0].Images.Single().Width.ToPixels());
            Assert.Equal((double)expectedPixels, reopened.Sheets[0].Range("A1:C2").CreateVisualSnapshot().Columns.Sum(column => column.Width));
        }

        [Fact]
        public void ExcelChart_TwoCellAnchorUsesImplicitWidthAndRefreshesWhenBaseChanges() {
            using ExcelDocument created = ExcelDocument.Create();
            ExcelSheet createdSheet = created.AddSheet("ImplicitChart");
            createdSheet.DefaultRowHeight(ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(15D)));
            createdSheet.Cell(1, 1).Value("Category");
            createdSheet.Cell(1, 2).Value("Value");
            createdSheet.Cell(2, 1).Value("Only");
            createdSheet.Cell(2, 2).Value(1);
            using ExcelDocument document = ImageExportEditPackage(created, "ImplicitChart", (workbook, worksheet) => {
                SetMissingGridFont(workbook);
                X.SheetFormatProperties format = worksheet.GetFirstChild<X.SheetFormatProperties>()!;
                format.BaseColumnWidth = 8U;
                format.DefaultColumnWidth = null;
            });
            ExcelSheet sheet = document.Sheets[0];
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 3 });
            ReplaceChartAnchorWithTwoCell(document,
                new Xdr.FromMarker(new Xdr.ColumnId("0"), new Xdr.ColumnOffset("0"), new Xdr.RowId("0"), new Xdr.RowOffset("0")),
                new Xdr.ToMarker(new Xdr.ColumnId("3"), new Xdr.ColumnOffset("0"), new Xdr.RowId("2"), new Xdr.RowOffset("0")));

            // The anchor is rewritten as drawing markup, so the chart is read again from the edited part.
            chart = Assert.Single(sheet.Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo before));
            Assert.Equal(192, before.Width.ToPixels());
            using ExcelDocument widened = ImageExportEditWorksheet(document, "ImplicitChart",
                worksheet => worksheet.GetFirstChild<X.SheetFormatProperties>()!.BaseColumnWidth = 12U);
            chart = Assert.Single(widened.Sheets[0].Charts);
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo after));
            Assert.Equal(288, after.Width.ToPixels());
        }

        [Theory]
        [InlineData(null)]
        [InlineData(false)]
        [InlineData(true)]
        public void ExcelDrawing_StoredColumnWidthAppliesRegardlessOfCustomWidthFlag(bool? customWidth) {
            using ExcelDocument created = ExcelDocument.Create();
            created.AddSheet("StoredWidth").DefaultRowHeight(ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(15D)));
            using ExcelDocument document = ImageExportEditPackage(created, "StoredWidth", (workbook, worksheet) => {
                SetMissingGridFont(workbook);
                worksheet.GetFirstChild<X.SheetFormatProperties>()!.BaseColumnWidth = 8U;
                worksheet.AddChild(new X.Columns(new X.Column {
                    Min = 1U, Max = 1U, Width = 20D,
                    CustomWidth = customWidth.HasValue ? new DocumentFormat.OpenXml.BooleanValue(customWidth.Value) : null
                }), true);
            });
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Only");
            sheet.Cell(2, 2).Value(1);
            ExcelImage image = sheet.AddImage("A1:A2", OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.SteelBlue)));
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 3 });
            ReplaceChartAnchorWithTwoCell(document,
                new Xdr.FromMarker(new Xdr.ColumnId("0"), new Xdr.ColumnOffset("0"), new Xdr.RowId("0"), new Xdr.RowOffset("0")),
                new Xdr.ToMarker(new Xdr.ColumnId("1"), new Xdr.ColumnOffset("0"), new Xdr.RowId("2"), new Xdr.RowOffset("0")));
            // The anchor is rewritten as drawing markup, so the drawings are read again from the edited part.
            image = Assert.Single(sheet.Images);
            chart = Assert.Single(sheet.Charts);

            Assert.Equal(140, image.Width.ToPixels());
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo before));
            Assert.Equal(140, before.Width.ToPixels());
            Assert.Equal(140, sheet.Range("A1:A2").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png }).Width);
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx })));
            Assert.Equal(140, reopened.Sheets[0].Images.Single().Width.ToPixels());
            Assert.True(reopened.Sheets[0].Charts.Single().TryGetSnapshot(out ExcelChartInfo after));
            Assert.Equal(140, after.Width.ToPixels());
            Assert.Equal(140, reopened.Sheets[0].Range("A1:A2").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png }).Width);
        }

        private static void SetMissingGridFont(WorkbookPart workbook) {
            // This exercises the supported seven-pixel missing-font fallback on every host;
            // installed-face measurements are independently compared with native Excel.
            WorkbookStylesPart part = workbook.WorkbookStylesPart ?? workbook.AddNewPart<WorkbookStylesPart>();
            part.Stylesheet ??= new X.Stylesheet(new X.Fonts(new X.Font(
                new X.FontName { Val = "OfficeIMO Missing Grid Font 28b06c8d" }, new X.FontSize { Val = 11D })),
                new X.Fills(new X.Fill()), new X.Borders(new X.Border()), new X.CellFormats(new X.CellFormat()));
            X.Font font = part.Stylesheet.Fonts!.Elements<X.Font>().First();
            font.GetFirstChild<X.FontName>()!.Val = "OfficeIMO Missing Grid Font 28b06c8d";
        }
    }
}
