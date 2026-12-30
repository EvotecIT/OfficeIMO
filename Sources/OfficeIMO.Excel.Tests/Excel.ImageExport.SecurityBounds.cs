using DocumentFormat.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Utilities;
using X = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class ExcelImageExportTests {
        [Fact]
        public void ExcelRange_ImageExportKeepsAnchorsInsideTallRequestedRanges() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("TallRange");
            sheet.AddImage(15000, 1, CreateSolidPng(8, 8, OfficeColor.FromRgb(37, 99, 235)), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(8),
                Height = OfficeIMO.OfficeLength.Pixels(8),
                Name = "DeepAnchor"
            });

            ExcelRangeVisualInfo snapshot = sheet.Range("A1:A20000").CreateVisualSnapshot(
                new ExcelImageExportOptions { Gridlines = null });

            ExcelVisualImage image = Assert.Single(snapshot.Images);
            Assert.Equal("TallRange!DeepAnchor", image.Source);
        }

        [Fact]
        public void ExcelChart_ImageExportSkipsWorksheetGeometryForOneCellAnchors() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("OneCell");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Only");
            sheet.Cell(2, 2).Value(1);
            sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 3 });
            using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
                X.Row invalidRow = new X.Row();
                invalidRow.SetAttribute(new OpenXmlAttribute("r", string.Empty, "invalid"));
                package.WorkbookPart!.WorksheetParts.Single().Worksheet!.GetFirstChild<X.SheetData>()!.Append(invalidRow);
            });
            ExcelChart chart = edited["OneCell"].Charts.Single();

            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.True(snapshot.Width.ToPixels() > 0);
            Assert.True(snapshot.Height.ToPixels() > 0);
        }

        [Fact]
        public void ExcelChart_ImageExportBoundsDuplicateRowDefinitionWork() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("DuplicateRows");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Only");
            sheet.Cell(2, 2).Value(1);
            sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 3 });
            using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
                DocumentFormat.OpenXml.Packaging.WorksheetPart worksheetPart = package.WorkbookPart!.WorksheetParts.Single();
                Xdr.WorksheetDrawing drawing = worksheetPart.DrawingsPart!.WorksheetDrawing!;
                Xdr.OneCellAnchor oneCellAnchor = Assert.Single(drawing.Elements<Xdr.OneCellAnchor>());
                Xdr.GraphicFrame frame = oneCellAnchor.GetFirstChild<Xdr.GraphicFrame>()!;
                frame.Remove();
                oneCellAnchor.Remove();
                drawing.Append(new Xdr.TwoCellAnchor(
                    new Xdr.FromMarker(new Xdr.ColumnId("0"), new Xdr.ColumnOffset("0"), new Xdr.RowId("0"), new Xdr.RowOffset("0")),
                    new Xdr.ToMarker(new Xdr.ColumnId("1"), new Xdr.ColumnOffset("0"), new Xdr.RowId("1"), new Xdr.RowOffset("0")),
                    frame,
                    new Xdr.ClientData()));

                X.SheetData sheetData = worksheetPart.Worksheet!.GetFirstChild<X.SheetData>()!;
                X.Row duplicate = new X.Row { RowIndex = 1U };
                sheetData.RemoveAllChildren<X.Row>();
                for (int index = 0; index < 100_000; index++) {
                    sheetData.Append((X.Row)duplicate.CloneNode(true));
                }
                X.Row invalidRow = new X.Row();
                invalidRow.SetAttribute(new OpenXmlAttribute("r", string.Empty, "invalid"));
                sheetData.Append(invalidRow);
            });
            ExcelChart chart = edited["DuplicateRows"].Charts.Single();

            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.True(snapshot.Width.ToPixels() > 0);
            Assert.True(snapshot.Height.ToPixels() > 0);
        }

        [Fact]
        public void ExcelChart_ImageExportCountsInvalidColumnDefinitionsAgainstWorkBudget() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            document.AddSheet("InvalidColumns");
            using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
                X.Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                var columns = new X.Columns();
                var invalid = new X.Column();
                for (int index = 0; index < 100_000; index++) {
                    columns.Append((X.Column)invalid.CloneNode(true));
                }
                columns.Append(new X.Column { Min = 1U, Max = 1U, Width = 50D, CustomWidth = true });
                worksheet.InsertBefore(columns, worksheet.GetFirstChild<X.SheetData>());
            });
            ExcelSheet sheet = edited["InvalidColumns"];

            ExcelWorksheetGeometryIndex geometry = sheet.ReadImagingGeometry(new ExcelImageExportOptions());

            using ExcelDocument baseline = ExcelDocument.Create(new MemoryStream());
            ExcelSheet baselineSheet = baseline.AddSheet("Default");
            int defaultWidth = baselineSheet.ReadImagingGeometry(new ExcelImageExportOptions()).GetSimpleColumnWidthPixels(1);
            Assert.Equal(defaultWidth, geometry.GetSimpleColumnWidthPixels(1));
        }

        [Fact]
        public void ExcelRange_ImageExportKeepsNearbyAnchorsThatOverlapThroughNegativeOffsets() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("NegativeOffset");
            sheet.AddImage(1, 2, CreateSolidPng(8, 8, OfficeColor.FromRgb(37, 99, 235)), new OfficeIMO.Excel.ExcelImageOptions {
                Width = OfficeIMO.OfficeLength.Pixels(64),
                Height = OfficeIMO.OfficeLength.Pixels(8),
                OffsetX = OfficeIMO.OfficeLength.Pixels(-50),
                Name = "Overlap"
            });

            ExcelRangeVisualInfo snapshot = sheet.Range("A1:A1").CreateVisualSnapshot(
                new ExcelImageExportOptions { Gridlines = null, DefaultColumnWidth = OfficeIMO.OfficeLength.Pixels(64) });

            ExcelVisualImage image = Assert.Single(snapshot.Images);
            Assert.InRange(image.X, 13D, 15D);
        }
    }
}
