using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Threaded = DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void Test_InsertRows_UpdatesWorkbookReferencesAndRowBoundMetadata() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.Insert.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet data = document.AddSheet("Data");
                ExcelSheet summary = document.AddSheet("Summary");

                data.Cell(1, 1).SetValue("Value");
                data.Cell(1, 2).SetValue("Link");
                data.Cell(2, 1).SetValue(10);
                data.Cell(2, 2).SetValue("First");
                data.Cell(3, 1).SetValue(20);
                data.Cell(3, 2).SetValue("Second");
                data.Cell(1, 5).SetFormula("SUM(A2:A3)+$A$3+SUM(2:3)+SUM(A3:A2)+SUM(3:2)+SUM(Data!A2:Data!A3)+SUM(Data!2:Data!3)");
                data.SetArrayFormula("C2:C3", "A2:A3*2");
                data.AddTable("A1:B3", hasHeader: true, name: "DataTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
                data.SetNamedRange("LocalData", "A2:A3", save: false);
                summary.SetNamedRange("SummaryLocal", "A2:A3", save: false);
                document.SetNamedRange("GlobalData", "'Data'!A2:A3", save: false);
                data.PageSetup.SetPrintTitles(firstRow: 2, lastRow: 3, firstColumn: null, lastColumn: null);
                summary.Cell(1, 1).SetFormula("'Data'!A3+A3");
                summary.SetInternalLink(2, 1, data, "A3", display: "Second value");
                data.Range("A2:A3").Validation().CustomFormula("A2>0");
                data.Range("B2:B3").ConditionalFormat().Formula("A2>0");
                data.SetComment(3, 1, "Second value");
                data.AddThreadedComment("A3", "Threaded second value");
                data.SetHyperlink(3, 2, "https://example.org", display: "Second");
                data.Range("D2:D3").Merge();
                data.Range("F1:G3").AutoFilter();
                data.AddManualRowPageBreak(3);
                data.AddSparklines("A2:B2", "H2");

                data.InsertRows(2);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart dataPart = GetStructuralWorksheetPart(spreadsheet, "Data");
                WorksheetPart summaryPart = GetStructuralWorksheetPart(spreadsheet, "Summary");
                Cell[] dataCells = dataPart.Worksheet.Descendants<Cell>().ToArray();
                Cell arrayAnchor = dataCells.Single(cell => cell.CellReference?.Value == "C3");
                DataValidation validation = Assert.Single(dataPart.Worksheet.Descendants<DataValidation>());
                ConditionalFormattingRule conditionalRule = Assert.Single(dataPart.Worksheet.Descendants<ConditionalFormattingRule>());
                Table table = Assert.Single(dataPart.TableDefinitionParts).Table;
                Comment comment = Assert.Single(dataPart.WorksheetCommentsPart!.Comments!.CommentList!.Elements<Comment>());
                Threaded.ThreadedComment threadedComment = Assert.Single(
                    dataPart.WorksheetThreadedCommentsParts.Single().ThreadedComments!.Elements<Threaded.ThreadedComment>());
                Hyperlink hyperlink = Assert.Single(dataPart.Worksheet.Descendants<Hyperlink>());
                MergeCell merge = Assert.Single(dataPart.Worksheet.Descendants<MergeCell>());
                AutoFilter worksheetFilter = dataPart.Worksheet.GetFirstChild<AutoFilter>()!;
                Break pageBreak = Assert.Single(dataPart.Worksheet.GetFirstChild<RowBreaks>()!.Elements<Break>());
                DocumentFormat.OpenXml.Office2010.Excel.Sparkline sparkline = Assert.Single(
                    dataPart.Worksheet.Descendants<DocumentFormat.OpenXml.Office2010.Excel.Sparkline>());
                DefinedName[] names = spreadsheet.WorkbookPart!.Workbook.DefinedNames!.Elements<DefinedName>().ToArray();

                Assert.Contains(dataCells, cell => cell.CellReference?.Value == "A3" && cell.CellValue?.Text == "10");
                Assert.Contains(dataCells, cell => cell.CellReference?.Value == "A4" && cell.CellValue?.Text == "20");
                Assert.Equal(
                    "SUM(A3:A4)+$A$4+SUM(3:4)+SUM(A4:A3)+SUM(4:3)+SUM(Data!A3:Data!A4)+SUM(Data!3:Data!4)",
                    dataCells.Single(cell => cell.CellReference?.Value == "E1").CellFormula!.Text);
                Assert.Equal("A3:A4*2", arrayAnchor.CellFormula!.Text);
                Assert.Equal("C3:C4", arrayAnchor.CellFormula.Reference!.Value);
                Assert.Equal("'Data'!A4+A3", summaryPart.Worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "A1").CellFormula!.Text);
                Assert.Equal("'Data'!A4", Assert.Single(summaryPart.Worksheet.Descendants<Hyperlink>()).Location!.Value);
                Assert.Equal("A1:B4", table.Reference!.Value);
                Assert.Equal("A1:B4", table.GetFirstChild<AutoFilter>()!.Reference!.Value);
                Assert.Equal("A3:A4", validation.SequenceOfReferences!.InnerText);
                Assert.Equal("A3>0", validation.Formula1!.Text);
                Assert.Equal("B3:B4", dataPart.Worksheet.Descendants<ConditionalFormatting>().Single().SequenceOfReferences!.InnerText);
                Assert.Equal("A3>0", Assert.Single(conditionalRule.Elements<Formula>()).Text);
                Assert.Equal("A4", comment.Reference!.Value);
                Assert.Equal("A4", threadedComment.Ref!.Value);
                Assert.Equal("B4", hyperlink.Reference!.Value);
                Assert.Equal("D3:D4", merge.Reference!.Value);
                Assert.Equal("F1:G4", worksheetFilter.Reference!.Value);
                Assert.Equal(4U, pageBreak.Id!.Value);
                Assert.Equal("H3", sparkline.ReferenceSequence!.Text);
                Assert.Equal("A3:B3", sparkline.Formula!.Text);
                Assert.Equal("'Data'!$A$3:$A$4", names.Single(name => name.Name?.Value == "GlobalData").Text);
                Assert.Equal("'Data'!$A$3:$A$4", names.Single(name => name.Name?.Value == "LocalData").Text);
                Assert.Equal("'Summary'!$A$2:$A$3", names.Single(name => name.Name?.Value == "SummaryLocal").Text);
                Assert.Equal("'Data'!$3:$4", names.Single(name => name.Name?.Value == "_xlnm.Print_Titles").Text);
                CalculationProperties calculation = spreadsheet.WorkbookPart.Workbook.GetFirstChild<CalculationProperties>()!;
                Assert.True(calculation.FullCalculationOnLoad!.Value);
                Assert.True(calculation.ForceFullCalculation!.Value);
                Assert.All(
                    spreadsheet.WorkbookPart.WorksheetParts.SelectMany(part => part.Worksheet.Descendants<CellFormula>()),
                    formula => Assert.True(formula.CalculateCell?.Value));
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
            }
        }

        [Fact]
        public void Test_DeleteRows_RewritesDeletedAndSurvivingFormulaReferences() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.Delete.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet data = document.AddSheet("Data");
                ExcelSheet summary = document.AddSheet("Summary");
                for (int row = 1; row <= 5; row++) {
                    data.Cell(row, 1).SetValue(row);
                }

                data.Cell(1, 5).SetFormula("SUM(A2:A5)+A3+A5+SUM(2:5)+SUM(3:4)+SUM(A5:A2)+SUM(5:2)+SUM(Data!A2:Data!A5)+SUM(Data!2:Data!5)");
                data.SetArrayFormula("C2:C5", "A2:A5*2");
                summary.Cell(1, 1).SetFormula("'Data'!A2:A5+'Data'!A3+A3");

                data.DeleteRows(3, 2);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart dataPart = GetStructuralWorksheetPart(spreadsheet, "Data");
                WorksheetPart summaryPart = GetStructuralWorksheetPart(spreadsheet, "Summary");
                Cell[] dataCells = dataPart.Worksheet.Descendants<Cell>().ToArray();
                Cell arrayAnchor = dataCells.Single(cell => cell.CellReference?.Value == "C2");

                Assert.Contains(dataCells, cell => cell.CellReference?.Value == "A3" && cell.CellValue?.Text == "5");
                Assert.Equal(
                    "SUM(A2:A3)+#REF!+A3+SUM(2:3)+SUM(#REF!)+SUM(A3:A2)+SUM(3:2)+SUM(Data!A2:Data!A3)+SUM(Data!2:Data!3)",
                    dataCells.Single(cell => cell.CellReference?.Value == "E1").CellFormula!.Text);
                Assert.Equal("A2:A3*2", arrayAnchor.CellFormula!.Text);
                Assert.Equal("C2:C3", arrayAnchor.CellFormula.Reference!.Value);
                Assert.Equal(
                    "'Data'!A2:A3+#REF!+A3",
                    summaryPart.Worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "A1").CellFormula!.Text);
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
            }
        }

        [Fact]
        public void Test_InsertRows_UpdatesPivotSourceAndLocation()
        {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.Pivot.xlsx");
            using (var document = ExcelDocument.Create(filePath))
            {
                ExcelSheet data = document.AddSheet("Data");
                data.Cell(1, 1).SetValue("Region");
                data.Cell(1, 2).SetValue("Sales");
                data.Cell(2, 1).SetValue("East");
                data.Cell(2, 2).SetValue(10);
                data.Cell(3, 1).SetValue("West");
                data.Cell(3, 2).SetValue(20);
                data.Cell(4, 1).SetValue("East");
                data.Cell(4, 2).SetValue(30);
                data.AddPivotTable("A1:B4", "E2", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
                data.InsertRows(2);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false))
            {
                PivotTablePart pivotPart = spreadsheet.WorkbookPart!.WorksheetParts.SelectMany(part => part.PivotTableParts).Single();
                WorksheetSource source = pivotPart.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheSource!.WorksheetSource!;
                Assert.Equal("A1:B5", source.Reference!.Value);
                Assert.Equal("E3:F4", pivotPart.PivotTableDefinition!.Location!.Reference!.Value);
                Assert.True(pivotPart.PivotTableCacheDefinitionPart.PivotCacheDefinition.RefreshOnLoad!.Value);
                Assert.False(pivotPart.PivotTableCacheDefinitionPart.PivotCacheDefinition.SaveData!.Value);
                Assert.Equal(4U, pivotPart.PivotTableCacheDefinitionPart.PivotCacheDefinition.RecordCount!.Value);
                Assert.Equal(0U, pivotPart.PivotTableCacheDefinitionPart.PivotTableCacheRecordsPart!.PivotCacheRecords!.Count!.Value);
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
            }
        }

        [Fact]
        public void Test_InsertRows_RewritesChartReferencesAndInvalidatesChangedCaches() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.Chart.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet data = document.AddSheet("Data");
                data.Cell(1, 1).SetValue("Category");
                data.Cell(1, 2).SetValue("Value");
                data.Cell(2, 1).SetValue("First");
                data.Cell(2, 2).SetValue(10);
                data.Cell(3, 1).SetValue("Second");
                data.Cell(3, 2).SetValue(20);
                data.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Title = "Values" });

                ChartPart chartPart = data.SdkWorksheetPart().DrawingsPart!.ChartParts.Single();
                Assert.Contains(
                    chartPart.ChartSpace.Descendants<C.Formula>(),
                    formula => formula.Parent!.ChildElements.Any(element =>
                        element.LocalName.EndsWith("Cache", System.StringComparison.OrdinalIgnoreCase)));

                data.InsertRows(2);
                document.Save();
            }

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false);
            ChartPart savedChart = GetStructuralWorksheetPart(spreadsheet, "Data")
                .DrawingsPart!.ChartParts.Single();
            C.Formula[] formulas = savedChart.ChartSpace.Descendants<C.Formula>().ToArray();
            C.Formula[] shiftedFormulas = formulas
                .Where(formula => formula.Text.EndsWith("$A$3:$A$4", System.StringComparison.Ordinal)
                    || formula.Text.EndsWith("$B$3:$B$4", System.StringComparison.Ordinal))
                .ToArray();

            Assert.Equal(2, shiftedFormulas.Length);
            Assert.DoesNotContain(formulas, formula =>
                formula.Text.EndsWith("$A$2:$A$3", System.StringComparison.Ordinal)
                    || formula.Text.EndsWith("$B$2:$B$3", System.StringComparison.Ordinal));
            Assert.All(shiftedFormulas, formula =>
                Assert.DoesNotContain(
                    formula.Parent!.ChildElements,
                    element => element.LocalName.EndsWith("Cache", System.StringComparison.OrdinalIgnoreCase)));
            Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
        }

        [Fact]
        public void Test_DeleteRows_MaterializesSharedFormulaGroupWhenItsAnchorIsDeleted() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.SharedFormula.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet data = document.AddSheet("Data");
                for (int row = 2; row <= 4; row++) {
                    data.Cell(row, 1).SetValue(row);
                }

                ExcelWorksheetGrid grid = data.GetOrCreateSheetData();
                for (int row = 2; row <= 4; row++) {
                    ExcelGridRow rowElement = grid.Rows.Single(item => item.RowIndex == (uint)row);
                    rowElement.Append(new ExcelGridCell {
                        Reference = $"B{row}",
                        CellFormula = row == 2
                            ? new ExcelGridFormula("A2*2") {
                                FormulaType = ExcelFormulaKind.Shared,
                                SharedIndex = 7U,
                                Reference = "B2:B4"
                            }
                            : new ExcelGridFormula {
                                FormulaType = ExcelFormulaKind.Shared,
                                SharedIndex = 7U
                            },
                        ValueText = (row * 2).ToString()
                    });
                }

                data.DeleteRows(2);
                document.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false)) {
                WorksheetPart dataPart = GetStructuralWorksheetPart(spreadsheet, "Data");
                Cell[] formulaCells = dataPart.Worksheet.Descendants<Cell>()
                    .Where(cell => cell.CellFormula != null)
                    .OrderBy(cell => cell.CellReference?.Value)
                    .ToArray();

                Assert.Equal(new[] { "B2", "B3" }, formulaCells.Select(cell => cell.CellReference!.Value).ToArray());
                Assert.Equal(new[] { "A2*2", "A3*2" }, formulaCells.Select(cell => cell.CellFormula!.Text).ToArray());
                Assert.All(formulaCells, cell => {
                    Assert.Null(cell.CellFormula!.FormulaType);
                    Assert.Null(cell.CellFormula.SharedIndex);
                    Assert.Null(cell.CellFormula.Reference);
                    Assert.True(cell.CellFormula.CalculateCell?.Value);
                });
                Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
            }
        }

        [Fact]
        public void Test_InsertRows_MaterializesCrossSheetSharedFormulasAndPreservesExternalReferences() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.CrossSheetShared.xlsx");

            using (var document = ExcelDocument.Create(filePath)) {
                ExcelSheet data = document.AddSheet("Data");
                ExcelSheet summary = document.AddSheet("Summary");
                for (int row = 2; row <= 4; row++) {
                    data.Cell(row, 1).SetValue(row);
                    summary.Cell(row, 1).SetValue(row);
                }

                ExcelWorksheetGrid grid = summary.GetOrCreateSheetData();
                for (int row = 2; row <= 4; row++) {
                    ExcelGridRow rowElement = grid.Rows.Single(item => item.RowIndex == (uint)row);
                    rowElement.Append(new ExcelGridCell {
                        Reference = $"B{row}",
                        CellFormula = row == 2
                            ? new ExcelGridFormula("'Data'!A2") {
                                FormulaType = ExcelFormulaKind.Shared,
                                SharedIndex = 12U,
                                Reference = "B2:B4"
                            }
                            : new ExcelGridFormula {
                                FormulaType = ExcelFormulaKind.Shared,
                                SharedIndex = 12U
                            }
                    });
                }
                summary.Cell(1, 4).SetFormula("[Other.xlsx]Data!A3+'[Other.xlsx]Data'!A3+Data:Other!A3+Other:Data!A3+'Data'!A3");

                data.InsertRows(3);
                document.Save();
            }

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, false);
            WorksheetPart summaryPart = GetStructuralWorksheetPart(spreadsheet, "Summary");
            Cell[] sharedCells = summaryPart.Worksheet.Descendants<Cell>()
                .Where(cell => cell.CellReference?.Value is "B2" or "B3" or "B4")
                .OrderBy(cell => cell.CellReference?.Value)
                .ToArray();
            Assert.Equal(new[] { "'Data'!A2", "'Data'!A4", "'Data'!A5" }, sharedCells.Select(cell => cell.CellFormula!.Text));
            Assert.All(sharedCells, cell => Assert.Null(cell.CellFormula!.FormulaType));
            Assert.Equal(
                "[Other.xlsx]Data!A3+'[Other.xlsx]Data'!A3+Data:Other!A3+Other:Data!A3+'Data'!A4",
                summaryPart.Worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "D1").CellFormula!.Text);
            Assert.Empty(new OpenXmlValidator().Validate(spreadsheet));
        }

        [Fact]
        public void Test_InsertRows_RejectsSharedFormulaFollowerOverflowBeforeMaterialization() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue(1);
            sheet.Cell(2, 1).SetValue(2);
            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            ExcelGridRow firstRow = grid.Rows.Single(row => row.RowIndex == 1U);
            ExcelGridRow secondRow = grid.Rows.Single(row => row.RowIndex == 2U);
            firstRow.Append(new ExcelGridCell {
                Reference = "B1",
                CellFormula = new ExcelGridFormula($"A{ExcelA1.MaxRows - 1}") {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = 21U,
                    Reference = "B1:B2"
                }
            });
            secondRow.Append(new ExcelGridCell {
                Reference = "B2",
                CellFormula = new ExcelGridFormula {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = 21U
                }
            });

            Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));
            ExcelGridFormula[] formulas = ExcelWorksheetScan.CellFormulas(grid).ToArray();
            Assert.All(formulas, formula => Assert.Equal(ExcelFormulaKind.Shared, formula.FormulaType!.Value));
            Assert.Equal($"A{ExcelA1.MaxRows - 1}", formulas[0].Text);
            Assert.True(string.IsNullOrEmpty(formulas[1].Text));
        }

        [Fact]
        public void Test_InsertRows_RejectsReferenceOverflowAtomically()
        {
            ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            try {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Keep");
                sheet.Cell(1, 2).SetValue("Value");
                sheet.Cell(2, 1).SetValue("Item");
                sheet.Cell(2, 2).SetValue(1);
                sheet.Cell(1, 10).SetFormula($"A{ExcelA1.MaxRows}");
                document.SetNamedRange("Bottom", $"'Data'!A{ExcelA1.MaxRows}", save: false);
                sheet.Range("C1").Validation().CustomFormula($"A{ExcelA1.MaxRows}>0");
                sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 4, Column = 4 });
                sheet.AddPivotTable("A1:B2", "E5", options: new ExcelPivotTableOptions { RowFields = new[] { "Keep" }, DataFields = new[] { new ExcelPivotDataField("Value", ExcelPivotDataFunction.Sum) } });
                sheet.AddSparklines("A1:B1", "D1");

                // Markup the engine has no editing API for is changed in the saved package, which the test reloads.
                void Edit(Action<WorksheetPart> edit) {
                    ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => edit(package.WorkbookPart!.WorksheetParts.Single()));
                    document.Dispose();
                    document = edited;
                    sheet = document["Data"];
                }
                static C.Formula ChartFormula(WorksheetPart part) =>
                    part.DrawingsPart!.ChartParts.Single().ChartSpace.Descendants<C.Formula>().First();
                static PivotTablePart Pivot(WorksheetPart part) => part.PivotTableParts.Single();
                static DocumentFormat.OpenXml.Office2010.Excel.Sparkline Sparkline(WorksheetPart part) =>
                    Assert.Single(part.Worksheet.Descendants<DocumentFormat.OpenXml.Office2010.Excel.Sparkline>());

                Edit(part => ChartFormula(part).Text = $"'Data'!$A${ExcelA1.MaxRows}");
                Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));
                sheet.Cell(1, 10).SetFormula("A1");
                Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));
                document.SetNamedRange("Bottom", "'Data'!A1", save: false);
                Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));
                Edit(part => Assert.Single(part.Worksheet.Descendants<DataValidation>()).Formula1!.Text = "A1>0");
                Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));
                Edit(part => {
                    ChartFormula(part).Text = "'Data'!$A$1";
                    Pivot(part).PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheSource!.WorksheetSource!.Reference = $"A{ExcelA1.MaxRows - 1}:B{ExcelA1.MaxRows}";
                });
                Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));
                Edit(part => {
                    Pivot(part).PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheSource!.WorksheetSource!.Reference = "A1:B2";
                    Pivot(part).PivotTableDefinition!.Location!.Reference = $"E{ExcelA1.MaxRows - 1}:F{ExcelA1.MaxRows}";
                });
                Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));
                Edit(part => {
                    Pivot(part).PivotTableDefinition!.Location!.Reference = "E5:F6";
                    Sparkline(part).ReferenceSequence!.Text = $"D{ExcelA1.MaxRows}";
                });
                Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));
                Edit(part => Sparkline(part).ReferenceSequence!.Text = "D1");
                sheet.AddManualRowPageBreak(ExcelA1.MaxRows);
                Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(1));
                Assert.Equal("Keep", sheet.Cell(1, 1).GetValue<string>());
                Assert.Equal((uint)ExcelA1.MaxRows, Assert.Single(sheet.SdkWorksheetPart().Worksheet.GetFirstChild<RowBreaks>()!.Elements<Break>()).Id!.Value);
            } finally {
                document.Dispose();
            }
        }

        [Fact]
        public void Test_StructuralRows_RejectsEditsThroughPivotOutput()
        {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Region");
            sheet.Cell(1, 2).SetValue("Sales");
            sheet.Cell(2, 1).SetValue("East");
            sheet.Cell(2, 2).SetValue(10);
            sheet.Cell(3, 1).SetValue("West");
            sheet.Cell(3, 2).SetValue(20);
            sheet.AddPivotTable("A1:B3", "E5", options: new ExcelPivotTableOptions { RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
            Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(6));
            Assert.Throws<InvalidOperationException>(() => sheet.DeleteRows(5));
            Assert.Equal("E5:F6", sheet.SdkWorksheetPart().PivotTableParts.Single().PivotTableDefinition!.Location!.Reference!.Value);
        }

        [Fact]
        public void Test_StructuralRows_RejectsOwnerBoundaryChangesBeforeMutation() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.OwnedRanges.xlsx");

            using var document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Value");
            sheet.Cell(1, 2).SetValue("Result");
            for (int row = 2; row <= 4; row++) {
                sheet.Cell(row, 1).SetValue(row);
                sheet.Cell(row, 2).SetValue(row * 2);
            }

            sheet.SetArrayFormula("C2:C4", "A2:A4*2");
            sheet.AddTable("A1:B4", hasHeader: true, name: "OwnedData", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);

            InvalidOperationException insertArray = Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(3));
            InvalidOperationException deleteArrayOwner = Assert.Throws<InvalidOperationException>(() => sheet.DeleteRows(2));
            InvalidOperationException deleteTableHeader = Assert.Throws<InvalidOperationException>(() => sheet.DeleteRows(1));

            Assert.Contains("array formula", insertArray.Message, System.StringComparison.OrdinalIgnoreCase);
            Assert.Contains("owner row", deleteArrayOwner.Message, System.StringComparison.OrdinalIgnoreCase);
            Assert.Contains("header row", deleteTableHeader.Message, System.StringComparison.OrdinalIgnoreCase);
            Assert.Equal(2, sheet.Cell(2, 1).GetValue<int>());
            Assert.Equal("A2:A4*2", sheet.GetFormulaText(2, 3));
            Assert.Equal("A1:B4", sheet.GetTableRange("OwnedData"));
        }

        [Fact]
        public void Test_StructuralRows_RejectsInvalidOrOverflowingOperationsBeforeMutation() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.StructuralRows.Bounds.xlsx");

            using var document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(ExcelA1.MaxRows, 1).SetValue("Last");

            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.InsertRows(0));
            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.InsertRows(1, 0));
            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.DeleteRows(ExcelA1.MaxRows, 2));
            Assert.Throws<InvalidOperationException>(() => sheet.InsertRows(ExcelA1.MaxRows));
            Assert.Equal("Last", sheet.Cell(ExcelA1.MaxRows, 1).GetValue<string>());
        }

        private static WorksheetPart GetStructuralWorksheetPart(SpreadsheetDocument spreadsheet, string sheetName) {
            Sheet sheet = spreadsheet.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>()
                .Single(candidate => candidate.Name?.Value == sheetName);
            return (WorksheetPart)spreadsheet.WorkbookPart.GetPartById(sheet.Id!.Value!);
        }
    }
}