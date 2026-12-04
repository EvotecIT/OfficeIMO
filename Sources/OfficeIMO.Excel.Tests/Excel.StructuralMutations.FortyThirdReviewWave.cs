using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Cx = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ModernChart_UpdateDataAllocatesAwayFromSharedChartPartRange() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelModernChart authored = created.AddSheet("Dashboard").AddModernChart(
                new ExcelChartData(
                    new[] { "A", "B" },
                    new[] { new ExcelChartSeries("Value", new[] { 1d, 2d }) }),
                1,
                1,
                ExcelModernChartType.Funnel);
            ExcelChartDataRange sharedRange = authored.DataRange!;
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Dashboard", worksheet => {
                DrawingsPart drawingsPart = worksheet.WorksheetPart!.DrawingsPart!;
                ExtendedChartPart originalPart = Assert.Single(drawingsPart.ExtendedChartParts);
                ExtendedChartPart sharedPart = drawingsPart.AddNewPart<ExtendedChartPart>();
                sharedPart.ChartSpace = (Cx.ChartSpace)originalPart.ChartSpace!.CloneNode(true);
                sharedPart.ChartSpace.Save();

                Xdr.OneCellAnchor duplicate = (Xdr.OneCellAnchor)drawingsPart.WorksheetDrawing!
                    .Elements<Xdr.OneCellAnchor>().Single().CloneNode(true);
                duplicate.Descendants<Xdr.NonVisualDrawingProperties>().Single().Id = 99U;
                duplicate.Descendants<Xdr.NonVisualDrawingProperties>().Single().Name = "Shared data chart";
                // Read back from a saved file, the SDK leaves the ChartEx reference as unknown markup inside the graphic data.
                duplicate.Descendants().Single(element => element.LocalName == "chart"
                        && element.NamespaceUri == "http://schemas.microsoft.com/office/drawing/2014/chartex")
                    .SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("r", "id",
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships", drawingsPart.GetIdOfPart(sharedPart)));
                drawingsPart.WorksheetDrawing.Append(duplicate);
                drawingsPart.WorksheetDrawing.Save();
            });
            ExcelSheet sheet = document.GetSheet("Dashboard");
            ExcelModernChart chart = sheet.ModernCharts.First();
            Assert.Equal(sharedRange.DataRangeA1, chart.DataRange!.DataRangeA1);

            chart.UpdateData(new ExcelChartData(
                new[] { "A", "B" },
                new[] { new ExcelChartSeries("Updated", new[] { 9d, 10d }) }));

            Assert.NotEqual(sharedRange.DataRangeA1, chart.DataRange!.DataRangeA1);
            ExcelSheet dataSheet = document[sharedRange.SheetName];
            Assert.Equal(1d, dataSheet.Cell(sharedRange.SeriesStartRow, sharedRange.SeriesStartColumn).GetValue<double>());
            Assert.Equal(2d, dataSheet.Cell(sharedRange.SeriesStartRow + 1, sharedRange.SeriesStartColumn).GetValue<double>());
            Assert.Contains(sheet.ModernCharts, item =>
                item.DataRange?.DataRangeA1 == sharedRange.DataRangeA1);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_ModernChart_MalformedDrawingRelationshipFailsBeforeBackingDataMutation() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Dashboard");
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Dashboard", worksheet =>
                worksheet.Append(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = "rIdMissing" }));
            ExcelSheet sheet = document.GetSheet("Dashboard");

            Assert.ThrowsAny<Exception>(() => sheet.AddModernChart(
                new ExcelChartData(
                    new[] { "A" },
                    new[] { new ExcelChartSeries("Value", new[] { 1d }) }),
                1,
                1,
                ExcelModernChartType.Funnel));

            Assert.Single(document.Sheets);
            Assert.Null(sheet.SdkWorksheetPart().DrawingsPart);
        }

        [Theory]
        [InlineData("1:1", "A1:XFD1", ExcelCellShiftDirection.Down, true, "2:2")]
        [InlineData("2:2", "A1:XFD1", ExcelCellShiftDirection.Up, false, "1:1")]
        [InlineData("1:1", "A1:XFD1", ExcelCellShiftDirection.Up, false, null)]
        [InlineData("A:A", "A1:A1048576", ExcelCellShiftDirection.Right, true, "B:B")]
        [InlineData("B:B", "A1:A1048576", ExcelCellShiftDirection.Left, false, "A:A")]
        [InlineData("A:A", "A1:A1048576", ExcelCellShiftDirection.Left, false, null)]
        public void Test_CellShiftReference_FullBandsRemapWholeRowsAndColumns(
            string reference,
            string affected,
            ExcelCellShiftDirection direction,
            bool inserting,
            string? expected) {
            ExcelReference? transformed = ExcelDocument.TransformCellShiftReference(
                ExcelReference.Parse(reference),
                ExcelReference.Parse(affected),
                direction,
                inserting);

            Assert.Equal(expected, transformed?.ToString());
        }

        [Fact]
        public void Test_RangeMove_ReplacesDestinationRangeMetadataBeforeMovingSourceRules() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue(1);
            sheet.Cell(1, 3).SetValue(9);
            sheet.Range("A1").Validation().List(new[] { "source" });
            sheet.Range("C1").Validation().List(new[] { "destination" });
            sheet.Range("A1").ConditionalFormat().Formula("A1=1");
            sheet.Range("C1").ConditionalFormat().Formula("C1=9");
            sheet.Protect();
            sheet.SetAllowedEditRange("Source", new[] { "A1" });
            sheet.SetAllowedEditRange("Destination", new[] { "C1" });
            sheet.AddIgnoredErrorRegion(new[] { "A1" }, ExcelIgnoredErrorKind.NumberStoredAsText);
            sheet.AddIgnoredErrorRegion(new[] { "C1" }, ExcelIgnoredErrorKind.Formula);

            sheet.Range("A1").MoveTo("C1");

            ExcelDataValidationInfo validation = Assert.Single(sheet.GetDataValidations());
            Assert.Equal("C1", validation.Range);
            Assert.Contains("source", validation.Formula1, StringComparison.Ordinal);
            ExcelConditionalFormattingInfo formatting = Assert.Single(sheet.GetConditionalFormattingRules());
            Assert.Equal("C1", formatting.Range);
            Assert.Contains("C1=1", formatting.Formulas);
            ExcelAllowedEditRangeInfo allowed = Assert.Single(sheet.GetAllowedEditRanges());
            Assert.Equal("Source", allowed.Name);
            Assert.Equal(new[] { "C1" }, allowed.Ranges);
            ExcelIgnoredErrorRegionInfo ignored = Assert.Single(sheet.GetIgnoredErrorRegions());
            Assert.Equal(new[] { "C1" }, ignored.Ranges);
            Assert.Equal(ExcelIgnoredErrorKind.NumberStoredAsText, ignored.Errors);
            Assert.Empty(document.ValidateOpenXml());
        }
    }
}
