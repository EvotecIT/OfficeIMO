using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Cx = DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralColumns_RewritesChartsheetAndExtendedChartReferencesAndCaches() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet authored = created.AddSheet("Data");
            authored.Cell(1, 2).SetValue(1);
            authored.Cell(1, 3).SetValue(2);

            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                WorkbookPart workbookPart = package.WorkbookPart!;
                ChartsheetPart chartsheetPart = workbookPart.AddNewPart<ChartsheetPart>();
                DrawingsPart drawingsPart = chartsheetPart.AddNewPart<DrawingsPart>();
                drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing();
                chartsheetPart.Chartsheet = new Chartsheet(
                    new DocumentFormat.OpenXml.Spreadsheet.Drawing {
                        Id = chartsheetPart.GetIdOfPart(drawingsPart)
                    });
                Sheets sheets = workbookPart.Workbook.Sheets!;
                uint nextSheetId = sheets.Elements<Sheet>().Max(sheet => sheet.SheetId?.Value ?? 0U) + 1U;
                sheets.Append(new Sheet {
                    Id = workbookPart.GetIdOfPart(chartsheetPart),
                    SheetId = nextSheetId,
                    Name = "Chart"
                });

                ChartPart classicPart = drawingsPart.AddNewPart<ChartPart>();
                var classicReference = new C.NumberReference(
                    new C.Formula("Data!$B$1:$C$1"),
                    new C.NumberingCache(
                        new C.PointCount { Val = 2U },
                        new C.NumericPoint(new C.NumericValue("1")) { Index = 0U },
                        new C.NumericPoint(new C.NumericValue("2")) { Index = 1U }));
                classicPart.ChartSpace = new C.ChartSpace(
                    new C.Chart(
                        new C.PlotArea(
                            new C.LineChart(
                                new C.Grouping { Val = C.GroupingValues.Standard },
                                new C.LineChartSeries(
                                    new C.Index { Val = 0U },
                                    new C.Order { Val = 0U },
                                    new C.Values(classicReference))))));

                ExtendedChartPart extendedPart = drawingsPart.AddNewPart<ExtendedChartPart>();
                var level = new Cx.NumericLevel(
                    new Cx.NumericValue("1") { Idx = 0U },
                    new Cx.NumericValue("2") { Idx = 1U }) { PtCount = 2U };
                extendedPart.ChartSpace = new Cx.ChartSpace(new Cx.NumericDimension(new Cx.Formula("Data!B1:C1"), level));
            });
            ExcelSheet data = document["Data"];

            data.InsertColumnsTransactional(2);

            using var saved = SdkPackageSnapshot.Open(document);
            DrawingsPart savedDrawings = Assert.Single(saved.WorkbookPart.ChartsheetParts).DrawingsPart!;
            C.NumberReference classic = Assert.Single(Assert.Single(savedDrawings.ChartParts).ChartSpace.Descendants<C.NumberReference>());
            // The SDK keeps chartex content unparsed in its typed tree, so read the saved chartex markup.
            System.Xml.Linq.XNamespace cx = "http://schemas.microsoft.com/office/drawing/2014/chartex";
            using Stream extendedChart = Assert.Single(savedDrawings.ExtendedChartParts).GetStream();
            System.Xml.Linq.XElement dimension = Assert.Single(System.Xml.Linq.XDocument.Load(extendedChart).Descendants(cx + "numDim"));
            Assert.Equal("Data!$C$1:$D$1", classic.Formula!.Text);
            Assert.Empty(classic.Elements<C.NumberingCache>());
            Assert.Equal("Data!C1:D1", Assert.Single(dimension.Elements(cx + "f")).Value);
            Assert.Empty(dimension.Elements(cx + "lvl"));
        }

        [Fact]
        public void Test_StructuralColumns_RemapsConnectionParametersAndRejectsTheirDeletion() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(created, package =>
                AttachSavedCellBackedConnection(package, "Data", "A5"));
            ExcelSheet sheet = document["Data"];

            sheet.InsertColumnsTransactional(1);
            Assert.Equal("B5", ReadSavedConnectionParameterCell(document));

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteColumnsTransactional(2));
            Assert.Contains("connection parameter", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal("B5", ReadSavedConnectionParameterCell(document));
        }

        [Fact]
        public void Test_StructuralColumns_RemapsCommentsAndVmlAnchors() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.SetComment(1, 2, "Shift me", author: "Tester");
            int[] before = ReadCommentVmlAnchor(Assert.Single(sheet.SdkWorksheetPart().VmlDrawingParts));

            sheet.InsertColumnsTransactional(2);

            Assert.True(sheet.HasComment(1, 3));
            Assert.False(sheet.HasComment(1, 2));
            int[] after = ReadCommentVmlAnchor(Assert.Single(sheet.SdkWorksheetPart().VmlDrawingParts));
            Assert.Equal(before[0] + 1, after[0]);
            Assert.Equal(before[4] + 1, after[4]);

            sheet.DeleteColumnsTransactional(3);
            Assert.False(sheet.HasComment(1, 3));
            WorksheetPart saved = sheet.SdkWorksheetPart();
            Assert.Null(saved.WorksheetCommentsPart);
            Assert.Empty(saved.VmlDrawingParts);
        }

        [Fact]
        public void Test_StructuralColumns_PreflightsUnsupportedAndOverflowingVmlAnchors() {
            using (var created = ExcelDocument.Create(new MemoryStream())) {
                created.AddSheet("Data").Cell(1, 1).SetValue("Keep");
                using var document = SdkPackageSnapshot.EditAndLoad(created, package =>
                    package.WorkbookPart!.WorksheetParts.Single().Worksheet.Append(new Controls()));
                ExcelSheet sheet = document["Data"];

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                    () => sheet.InsertColumnsTransactional(1));

                Assert.Contains("form controls", exception.Message, StringComparison.OrdinalIgnoreCase);
                Assert.Equal("Keep", sheet.Cell(1, 1).GetValue<string>());
            }

            using (var created = ExcelDocument.Create(new MemoryStream())) {
                created.AddSheet("Data").SetComment(1, 2, "Keep", author: "Tester");
                using var document = SdkPackageSnapshot.EditAndLoad(created, package =>
                    SetCommentVmlAnchor(package.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts.Single(),
                        "16383, 15, 0, 2, 16384, 15, 3, 4"));
                ExcelSheet sheet = document["Data"];

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                    () => sheet.InsertColumnsTransactional(ExcelA1.MaxColumns));

                Assert.Contains("comment note anchor", exception.Message, StringComparison.OrdinalIgnoreCase);
                Assert.True(sheet.HasComment(1, 2));
            }
        }

        [Fact]
        public void Test_StructuralMutations_MaterializeSharedFormulasBeforeDeletingTheirMaster() {
            using (var document = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet sheet = CreateHorizontalSharedFormulaSheet(document);

                sheet.DeleteColumnsTransactional(2);

                AssertMaterializedSurvivingFormulas(sheet);
            }

            using (var document = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet sheet = CreateHorizontalSharedFormulaSheet(document);

                sheet.DeleteCells("B1", ExcelCellShiftDirection.Left);

                AssertMaterializedSurvivingFormulas(sheet);
            }
        }

        [Fact]
        public void Test_RangeMutations_RejectR1C1WorkbookMode() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data").Cell(1, 1).SetValue(1);
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Workbook workbook = package.WorkbookPart!.Workbook;
                CalculationProperties calculation = workbook.GetFirstChild<CalculationProperties>()
                    ?? workbook.AppendChild(new CalculationProperties());
                calculation.ReferenceMode = ReferenceModeValues.R1C1;
            });
            ExcelSheet sheet = document["Data"];

            InvalidOperationException shift = Assert.Throws<InvalidOperationException>(
                () => sheet.PlanInsertCells("A1", ExcelCellShiftDirection.Right));
            InvalidOperationException copy = Assert.Throws<InvalidOperationException>(
                () => sheet.PlanCopyRange("A1", "B1"));

            Assert.Contains("R1C1", shift.Message);
            Assert.Contains("R1C1", copy.Message);
        }

        [Fact]
        public void Test_RangeMutationPlanning_EnforcesScanBudgets() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue(1);
            sheet.Cell(2, 1).SetValue(2);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.PlanInsertCells(
                    "A1",
                    ExcelCellShiftDirection.Down,
                    new ExcelMutationPlanOptions {
                        MaximumScannedElements = 1,
                        MaximumScannedCharacters = 1_000_000
                    }));

            Assert.Contains("MaximumScannedElements", exception.Message);
            Assert.Equal(1, sheet.Cell(1, 1).GetValue<int>());
            Assert.Equal(2, sheet.Cell(2, 1).GetValue<int>());
        }

        [Fact]
        public void Test_CopyRange_EmitsRefWhenRelativeFormulaCrossesWorksheetBoundary() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 2).SetFormula("A1");

            sheet.Range("B1").CopyTo("A1");

            Assert.Equal("#REF!", sheet.GetFormulaText(1, 1));
        }

        private static ExcelSheet CreateHorizontalSharedFormulaSheet(ExcelDocument document) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue(1);
            ExcelGridRow row = Assert.Single(sheet.GetWorksheetGridIncludingPendingCells().Rows);
            row.Append(new ExcelGridCell {
                Reference = "B1",
                CellFormula = new ExcelGridFormula("$A1*2") {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = 91U,
                    Reference = "B1:D1"
                }
            });
            row.Append(new ExcelGridCell {
                Reference = "C1",
                CellFormula = new ExcelGridFormula {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = 91U
                }
            });
            row.Append(new ExcelGridCell {
                Reference = "D1",
                CellFormula = new ExcelGridFormula {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = 91U
                }
            });
            return sheet;
        }

        private static void AssertMaterializedSurvivingFormulas(ExcelSheet sheet) {
            ExcelGridCell[] cells = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Where(cell => cell.CellFormula != null)
                .OrderBy(cell => cell.Reference)
                .ToArray();
            Assert.Equal(new[] { "B1", "C1" }, cells.Select(cell => cell.Reference!).ToArray());
            Assert.Equal(new[] { "$A1*2", "$A1*2" }, cells.Select(cell => cell.CellFormula!.Text).ToArray());
            Assert.All(cells, cell => {
                Assert.Null(cell.CellFormula!.FormulaType);
                Assert.Null(cell.CellFormula.SharedIndex);
                Assert.True(cell.CellFormula.CalculateCell!.Value);
            });
        }

        /// <summary>Adds a cell-backed connection parameter and its query table to a saved package.</summary>
        private static void AttachSavedCellBackedConnection(SpreadsheetDocument package, string sheetName, string cellReference) {
            WorkbookPart workbookPart = package.WorkbookPart!;
            ConnectionsPart connectionsPart = workbookPart.AddNewPart<ConnectionsPart>();
            connectionsPart.Connections = new Connections(
                new Connection(
                    new Parameters(new Parameter {
                        Name = "Input",
                        ParameterType = ParameterValues.Cell,
                        Cell = cellReference
                    }) { Count = 1U }) {
                    Id = 1U,
                    Name = "Query",
                    Type = 5U,
                    RefreshedVersion = 7
                });
            Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(sheet => sheet.Name?.Value == sheetName);
            QueryTablePart queryTablePart = ((WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!)).AddNewPart<QueryTablePart>();
            queryTablePart.QueryTable = new QueryTable {
                Name = "Query",
                ConnectionId = 1U
            };
        }

        private static string? ReadSavedConnectionParameterCell(ExcelDocument document) {
            using var saved = SdkPackageSnapshot.Open(document);
            return saved.WorkbookPart.ConnectionsPart!.Connections!.Descendants<Parameter>().Single().Cell?.Value;
        }

        private static int[] ReadCommentVmlAnchor(VmlDrawingPart part) {
            using Stream stream = part.GetStream();
            XDocument document = XDocument.Load(stream);
            XNamespace x = "urn:schemas-microsoft-com:office:excel";
            return Assert.Single(document.Descendants(x + "Anchor"))
                .Value.Split(',')
                .Select(value => int.Parse(value.Trim(), System.Globalization.CultureInfo.InvariantCulture))
                .ToArray();
        }

        private static void SetCommentVmlAnchor(VmlDrawingPart part, string value) {
            XDocument document;
            using (Stream stream = part.GetStream()) document = XDocument.Load(stream);
            XNamespace x = "urn:schemas-microsoft-com:office:excel";
            Assert.Single(document.Descendants(x + "Anchor")).Value = value;
            using Stream output = part.GetStream(FileMode.Create, FileAccess.Write);
            document.Save(output, SaveOptions.DisableFormatting);
        }
    }
}
