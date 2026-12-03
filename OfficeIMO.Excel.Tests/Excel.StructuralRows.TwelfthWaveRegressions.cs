using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_StructuralRows_DoesNotRewriteSpacedFunctionTokensAsCells() {
            using var document = ExcelDocument.Create(new MemoryStream());
            document.Calculation.RegisterCustomFunction(
                "ABC10",
                (_, _) => ExcelFormulaValue.FromNumber(1));
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetFormula("LOG10 (A1)+ABC10 (A1)");

            sheet.InsertRows(5);

            ExcelGridCell formulaCell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "A1");
            Assert.Equal("LOG10 (A1)+ABC10 (A1)", formulaCell.CellFormula!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RemapsAndPreflightsConsolidatedPivotRangeSets() {
            using (var created = ExcelDocument.Create(new MemoryStream())) {
                CreatePivotSheet(created);
                using ExcelDocument document = SdkMarkupEdits.EditPivotAndLoad(created, "Data", part => {
                    PivotTableCacheDefinitionPart cachePart = part.PivotTableCacheDefinitionPart!;
                    var rangeSet = new RangeSet { Sheet = "Data", Reference = "A5:B6" };
                    cachePart.PivotCacheDefinition!.CacheSource = new CacheSource(
                        new Consolidation(
                            new RangeSets(rangeSet) { Count = 1U })) {
                        Type = SourceValues.Consolidation
                    };
                    cachePart.PivotCacheDefinition.RefreshOnLoad = false;
                    cachePart.PivotCacheDefinition.SaveData = true;
                });
                ExcelSheet sheet = document.GetSheet("Data");

                sheet.InsertRows(5);

                using var snapshot = SdkPackageSnapshot.Open(document);
                PivotCacheDefinition cache = SdkMarkupEdits.PivotPart(snapshot, "Data").PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
                Assert.Equal("A6:B7", cache.Descendants<RangeSet>().Single().Reference!.Value);
                Assert.True(cache.RefreshOnLoad!.Value);
                Assert.False(cache.SaveData!.Value);
            }

            using (var created = ExcelDocument.Create(new MemoryStream())) {
                CreatePivotSheet(created);
                using ExcelDocument document = SdkMarkupEdits.EditPivotAndLoad(created, "Data", part => {
                    var rangeSet = new RangeSet {
                        Sheet = "Data",
                        Reference = $"A{ExcelA1.MaxRows}"
                    };
                    part.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheSource = new CacheSource(
                        new Consolidation(
                            new RangeSets(rangeSet) { Count = 1U })) {
                        Type = SourceValues.Consolidation
                    };
                });
                ExcelSheet sheet = document.GetSheet("Data");

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                    () => sheet.InsertRows(1));

                Assert.Contains("row limit", exception.Message);
                using var snapshot = SdkPackageSnapshot.Open(document);
                Assert.Equal($"A{ExcelA1.MaxRows}", SdkMarkupEdits.PivotPart(snapshot, "Data")
                    .PivotTableCacheDefinitionPart!.PivotCacheDefinition!.Descendants<RangeSet>().Single().Reference!.Value);
            }
        }

        [Fact]
        public void Test_StructuralRows_PreflightsScenarioInputCells() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet =>
                worksheet.Append(
                    new Scenarios(
                        new Scenario(new InputCells {
                            CellReference = $"A{ExcelA1.MaxRows}",
                            Val = "Keep"
                        }) {
                            Name = "Boundary",
                            Count = 1U
                        })));
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(1));

            Assert.Contains("row limit", exception.Message);
            Assert.Equal($"A{ExcelA1.MaxRows}", sheet.SdkWorksheetPart().Worksheet.Descendants<InputCells>().Single().CellReference!.Value);
        }

        [Fact]
        public void Test_StructuralRows_RemapsAndPreflightsCellBackedConnectionParameters() {
            using (var document = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet sheet = document.AddSheet("Data");
                AttachCellBackedConnection(document, sheet, "A5");

                sheet.InsertRows(5);

                Assert.Equal("A6", ConnectionParameterCell(document));
            }

            using (var document = ExcelDocument.Create(new MemoryStream())) {
                ExcelSheet sheet = document.AddSheet("Data");
                AttachCellBackedConnection(
                    document,
                    sheet,
                    $"A{ExcelA1.MaxRows}");

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                    () => sheet.InsertRows(1));

                Assert.Contains("row limit", exception.Message);
                Assert.Equal($"A{ExcelA1.MaxRows}", ConnectionParameterCell(document));
            }
        }

        [Fact]
        public void Test_StructuralRows_RewritesAndPreflightsFormulaConditionalThresholds() {
            using (var created = ExcelDocument.Create(new MemoryStream())) {
                created.AddSheet("Data").Cell(5, 1).SetValue(1);
                using ExcelDocument document = AppendFormulaThreshold(created, "Data", "C5:C6", "A5");
                ExcelSheet data = document.GetSheet("Data");

                data.InsertRows(5);

                Assert.Equal("A6", FormulaThreshold(document, "Data"));
            }

            using (var created = ExcelDocument.Create(new MemoryStream())) {
                created.AddSheet("Data").Cell(5, 1).SetValue(1);
                created.AddSheet("Summary");
                using ExcelDocument document = AppendFormulaThreshold(created, "Summary", "C2:C3", "Data!A5");
                ExcelSheet data = document.GetSheet("Data");

                data.InsertRows(5);

                Assert.Equal("Data!A6", FormulaThreshold(document, "Summary"));
            }

            using (var created = ExcelDocument.Create(new MemoryStream())) {
                created.AddSheet("Data");
                created.AddSheet("Summary");
                using ExcelDocument document = AppendFormulaThreshold(created, "Summary", "C2:C3", $"Data!A{ExcelA1.MaxRows}");
                ExcelSheet data = document.GetSheet("Data");

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                    () => data.InsertRows(1));

                Assert.Contains("row limit", exception.Message);
                Assert.Equal($"Data!A{ExcelA1.MaxRows}", FormulaThreshold(document, "Summary"));
            }
        }

        private static ExcelSheet CreatePivotSheet(ExcelDocument document)
        {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Region");
            sheet.Cell(1, 2).SetValue("Sales");
            sheet.Cell(2, 1).SetValue("East");
            sheet.Cell(2, 2).SetValue(10);
            sheet.Cell(3, 1).SetValue("West");
            sheet.Cell(3, 2).SetValue(20);
            sheet.AddPivotTable("A1:B3", "E10", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
            return sheet;
        }

        /// <summary>
        /// Adds a connection whose parameter reads <paramref name="cellReference"/> and a query table on
        /// <paramref name="sheet"/> that uses it, written into the engine's package parts. Returns the parameter as
        /// authored; read the stored value after an edit with <see cref="ConnectionParameterCell"/>.
        /// </summary>
        private static Parameter AttachCellBackedConnection(
            ExcelDocument document,
            ExcelSheet sheet,
            string cellReference) {
            var parameter = new Parameter {
                Name = "Input",
                ParameterType = ParameterValues.Cell,
                Cell = cellReference
            };
            var connections = new Connections(
                new Connection(
                    new Parameters(parameter) { Count = 1U }) {
                    Id = 1U,
                    Name = "Query",
                    Type = 5U,
                    RefreshedVersion = 7
                });
            OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(document)
                .AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.Connections)
                .Feed(System.Text.Encoding.UTF8.GetBytes(connections.OuterXml));
            var queryTable = new QueryTable {
                Name = "Query",
                ConnectionId = 1U
            };
            sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.QueryTable)
                .Feed(System.Text.Encoding.UTF8.GetBytes(queryTable.OuterXml));
            return (Parameter)parameter.CloneNode(true);
        }

        /// <summary>The cell the connection parameter added by <see cref="AttachCellBackedConnection"/> reads, as saved.</summary>
        private static string? ConnectionParameterCell(ExcelDocument document) {
            using var snapshot = SdkPackageSnapshot.Open(document);
            return snapshot.WorkbookPart.ConnectionsPart!.Connections!.Descendants<Parameter>().Single().Cell?.Value;
        }

        /// <summary>Adds a data bar whose minimum is <paramref name="formula"/> to a saved copy and loads it.</summary>
        private static ExcelDocument AppendFormulaThreshold(
            ExcelDocument document,
            string sheetName,
            string appliesTo,
            string formula) =>
            SdkMarkupEdits.EditWorksheetAndLoad(document, sheetName, worksheet => {
                var rule = new ConditionalFormattingRule(
                    new DataBar(
                        new ConditionalFormatValueObject {
                            Type = ConditionalFormatValueObjectValues.Formula,
                            Val = formula
                        },
                        new ConditionalFormatValueObject {
                            Type = ConditionalFormatValueObjectValues.Max
                        },
                        new Color { Rgb = "FF4F81BD" })) {
                    Type = ConditionalFormatValues.DataBar,
                    Priority = 1
                };
                worksheet.Append(
                    new ConditionalFormatting(rule) {
                        SequenceOfReferences = new ListValue<StringValue> {
                            InnerText = appliesTo
                        }
                    });
            });

        /// <summary>The saved formula threshold added by <see cref="AppendFormulaThreshold"/>.</summary>
        private static string? FormulaThreshold(ExcelDocument document, string sheetName) {
            using var snapshot = SdkPackageSnapshot.Open(document);
            return snapshot.Worksheet(sheetName).Worksheet.Descendants<ConditionalFormatValueObject>()
                .Single(threshold => threshold.Type?.Value == ConditionalFormatValueObjectValues.Formula).Val?.Value;
        }
    }
}