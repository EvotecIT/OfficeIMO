using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Cx = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_RemapsCustomSheetViewRowBreaks() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet.Append(new CustomSheetViews(
                    new CustomSheetView(new RowBreaks(new Break { Id = 5U, ManualPageBreak = true }) {
                        Count = 1U,
                        ManualBreakCount = 1U
                    }) {
                        Guid = "{3A8A536C-D046-4D47-B259-BE24A7363D7F}"
                    })));
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(3, 2);

            using var snapshot = SdkPackageSnapshot.Open(document);
            RowBreaks rowBreaks = snapshot.Worksheet("Data").Worksheet.GetFirstChild<CustomSheetViews>()!.Descendants<RowBreaks>().Single();
            Break pageBreak = Assert.Single(rowBreaks.Elements<Break>());
            Assert.Equal(7U, pageBreak.Id!.Value);
            Assert.Equal(1U, rowBreaks.Count!.Value);
            Assert.Equal(1U, rowBreaks.ManualBreakCount!.Value);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_StructuralRows_PreflightsCustomSheetViewRowBreaks() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Cell(1, 1).SetValue("keep");
            using var document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet.Append(new CustomSheetViews(
                    new CustomSheetView(
                        new RowBreaks(new Break { Id = (uint)ExcelA1.MaxRows, ManualPageBreak = true }) {
                            Count = 1U,
                            ManualBreakCount = 1U
                        }) {
                        Guid = "{366440C1-9E84-4299-A4ED-8D63C661BAC7}"
                    })));
            ExcelSheet sheet = document["Data"];

            Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));

            using var snapshot = SdkPackageSnapshot.Open(document);
            Break pageBreak = snapshot.Worksheet("Data").Worksheet.GetFirstChild<CustomSheetViews>()!.Descendants<Break>().Single();
            Assert.Equal((uint)ExcelA1.MaxRows, pageBreak.Id!.Value);
            Assert.Equal("keep", sheet.Cell(1, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_RemapsOffice2010SortConditions() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(1, 1).SetValue("Value");
            sourceSheet.Cell(2, 1).SetValue(1);
            sourceSheet.Cell(3, 1).SetValue(2);
            sourceSheet.Range("A1:A3").AutoFilter();
            using var document = SdkPackageSnapshot.EditAndLoad(source, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet.GetFirstChild<AutoFilter>()!.Append(
                    new SortState(new X14.SortCondition { Reference = "A2:A3" }) { Reference = "A2:A3" }));
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(2);

            using var snapshot = SdkPackageSnapshot.Open(document);
            X14.SortCondition worksheetCondition = snapshot.Worksheet("Data").Worksheet.GetFirstChild<AutoFilter>()!.Descendants<X14.SortCondition>().Single();
            Assert.Equal("A3:A4", worksheetCondition.Reference!.Value);
        }

        [Fact]
        public void Test_StructuralRows_InvalidatesExtendedChartDimensionCaches() {
            using var source = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sourceSheet = source.AddSheet("Data");
            sourceSheet.Cell(2, 1).SetValue(1);
            sourceSheet.Cell(3, 1).SetValue(2);
            using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                DrawingsPart drawingsPart = package.WorkbookPart!.WorksheetParts.Single().AddNewPart<DrawingsPart>();
                drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing();
                ExtendedChartPart chartPart = drawingsPart.AddNewPart<ExtendedChartPart>();
                var level = new Cx.NumericLevel(
                    new Cx.NumericValue("1") { Idx = 0U },
                    new Cx.NumericValue("2") { Idx = 1U }) {
                    PtCount = 2U
                };
                chartPart.ChartSpace = new Cx.ChartSpace(new Cx.NumericDimension(new Cx.Formula("A2:A3"), level));
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(2);

            using var snapshot = SdkPackageSnapshot.Open(document);
            // The reopened chart space holds numDim outside the schema position, so it is read by name.
            OpenXmlElement dimension = snapshot.Worksheet("Data").DrawingsPart!.ExtendedChartParts.Single().ChartSpace!
                .Descendants().Single(element => element.LocalName == "numDim");
            OpenXmlElement formula = dimension.ChildElements.Single(element => element.LocalName == "f");
            Assert.Equal("A3:A4", formula.InnerText);
            Assert.DoesNotContain(dimension.ChildElements, element => element.LocalName == "lvl");
        }

        [Theory]
        [InlineData(false, "6", "6")]
        [InlineData(true, "4", "1048575")]
        public void Test_StructuralRows_ValidatesAndRemapsEverySavedDrawingBranch(
            bool fallbackOverflows, string expectedChoiceRow, string expectedFallbackRow) {
            using var output = new MemoryStream();
            using (var source = ExcelDocument.Create()) {
                string sheetName = CreateDrawingSheet(source).Name;
                using var document = SdkPackageSnapshot.EditAndLoad(source, package => {
                    Xdr.WorksheetDrawing drawing = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.WorksheetDrawing!;
                    Xdr.OneCellAnchor original = Assert.Single(drawing.Elements<Xdr.OneCellAnchor>());
                    Xdr.OneCellAnchor fallbackAnchor = (Xdr.OneCellAnchor)original.CloneNode(true);
                    if (fallbackOverflows) fallbackAnchor.FromMarker!.RowId!.Text = "1048575";
                    original.Remove();
                    var choice = new AlternateContentChoice(original) { Requires = "xdr" };
                    choice.AddNamespaceDeclaration("xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing");
                    drawing.Append(new AlternateContent(choice, new AlternateContentFallback(fallbackAnchor)));
                });
                ExcelSheet sheet = document[sheetName];
                sheet.Cell("A5").SetValue(123);

                if (fallbackOverflows) {
                    InvalidOperationException error = Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(5, 2));
                    Assert.Contains("drawing anchor beyond Excel's row limit", error.Message);
                } else {
                    sheet.InsertRows(5, 2);
                }

                Assert.Empty(document.ValidateOpenXml());
                document.Save(output);
            }

            output.Position = 0;
            using var reopened = SpreadsheetDocument.Open(output, false);
            WorksheetPart worksheet = Assert.Single(reopened.WorkbookPart!.WorksheetParts);
            AlternateContent alternateContent = Assert.Single(worksheet.DrawingsPart!.WorksheetDrawing!.Elements<AlternateContent>());
            Xdr.OneCellAnchor selected = Assert.Single(alternateContent.GetFirstChild<AlternateContentChoice>()!.Elements<Xdr.OneCellAnchor>());
            Xdr.OneCellAnchor fallback = Assert.Single(alternateContent.GetFirstChild<AlternateContentFallback>()!.Elements<Xdr.OneCellAnchor>());
            Assert.Equal(expectedChoiceRow, selected.FromMarker!.RowId!.Text);
            Assert.Equal(expectedFallbackRow, fallback.FromMarker!.RowId!.Text);
            Cell marker = Assert.Single(worksheet.Worksheet.Descendants<Cell>(), cell => cell.CellReference!.Value == (fallbackOverflows ? "A5" : "A7"));
            Assert.Equal("123", marker.CellValue!.Text);
        }
    }
}
