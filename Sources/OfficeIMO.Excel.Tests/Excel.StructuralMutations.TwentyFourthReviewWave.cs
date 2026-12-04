using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_MutationDiagnostics_ObserveCancellation() {
            using var document = ExcelDocument.Create(new MemoryStream());
            document.AddSheet("Data").Cell(1, 1).SetValue("value");
            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();

            Assert.ThrowsAny<OperationCanceledException>(() =>
                document.GetMutationDiagnostics(100, cancellation.Token));
        }

        [Fact]
        public async Task Test_QueryBackedTable_RefreshPreservesTotalsRow() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelQueryBackedTableInfo source = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "TotalsQuery",
                WorksheetName = sheet.Name,
                TableName = "TotalsResults",
                ColumnNames = new[] { "Region", "Amount" }
            });
            // A totals row has no public setter on a query-backed table; state it in the table definition. The workbook
            // stays the one that defined the query, since a loaded workbook may not run its connection commands.
            OfficeIMO.OpenXml.Internal.OfficeXmlNode definition = Assert.Single(OfficeIMO.Excel.OpenXml.ExcelPartRef.Worksheet(sheet)
                .PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.Table)).Root;
            definition.SetAttribute("ref", "A1:B3");
            definition.SetAttribute("totalsRowShown", "1");
            definition.SetAttribute("totalsRowCount", "1");
            Assert.Single(XlsbWorkbookChildren(definition, "autoFilter")).SetAttribute("ref", "A1:B2");
            List<OfficeIMO.OpenXml.Internal.OfficeXmlNode> definedColumns = XlsbWorkbookChildren(
                Assert.Single(XlsbWorkbookChildren(definition, "tableColumns")), "tableColumn");
            definedColumns[0].SetAttribute("totalsRowLabel", "Total");
            definedColumns[1].Append(definedColumns[1].CreateElement(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "totalsRowFormula"))
                .SetInnerText("SUBTOTAL(109,[Amount])");
            sheet.Cell(2, 1).SetValue("old");
            sheet.Cell(2, 2).SetValue(1d);
            sheet.Cell(3, 1).SetValue("Total");
            sheet.Cell(3, 2).SetFormula("SUBTOTAL(109,[Amount])");

            var host = new StubQueryHost(new ExcelQueryExecutionResult(
                new[] { "Region", "Amount" },
                new IReadOnlyList<object?>[] {
                    new object?[] { "East", 10d },
                    new object?[] { "West", 20d }
                }));
            ExcelQueryRefreshResult refreshed = await document.RefreshQueryAsync(
                source.TableName,
                host,
                new ExcelQueryExecutionPolicy { AllowExecution = true });

            Assert.Equal("A1:B4", refreshed.Range);
            Table table = sheet.SdkWorksheetPart().TableDefinitionParts.Single().Table!;
            TableColumn[] columns = table.TableColumns!.Elements<TableColumn>().ToArray();
            Assert.Equal("A1:B4", table.Reference!.Value);
            Assert.Equal("A1:B3", table.AutoFilter!.Reference!.Value);
            Assert.Equal("Total", sheet.Cell(4, 1).GetValue<string>());
            Assert.Equal("SUBTOTAL(109,[Amount])", sheet.GetFormulaText(4, 2));
            Assert.Equal("Total", columns[0].TotalsRowLabel!.Value);
            Assert.Equal("SUBTOTAL(109,[Amount])", columns[1].TotalsRowFormula!.Text);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_ModernChart_GrowingUpdatesReuseAndReleaseOwnedDataRows() {
            using var stream = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Dashboard");
                ExcelModernChart chart = sheet.AddModernChart(
                    CreateModernChartData(1),
                    row: 2,
                    column: 2,
                    ExcelModernChartType.Funnel);
                int maximumStartRow = chart.DataRange!.StartRow;
                for (int count = 2; count <= 40; count++) {
                    chart.UpdateData(CreateModernChartData(count));
                    maximumStartRow = Math.Max(maximumStartRow, chart.DataRange!.StartRow);
                }
                Assert.True(maximumStartRow < 250, $"Chart data allocation reached row {maximumStartRow}.");
                document.Save(stream);
            }

            stream.Position = 0;
            using (var loaded = ExcelDocument.Load(stream)) {
                ExcelModernChart chart = Assert.Single(loaded["Dashboard"].ModernCharts);
                Assert.True(chart.DataRange!.HasHeaderRow);
                chart.UpdateData(CreateModernChartData(41));
                ExcelSheet dataSheet = loaded[chart.DataRange.SheetName];
                chart.Remove();
                Assert.DoesNotContain(ExcelWorksheetScan.Cells(dataSheet.GetOrCreateSheetData()), cell =>
                    cell.CellFormula != null || cell.ValueText != null || cell.InlineString.Exists);
                Assert.Empty(loaded.ValidateOpenXml());
            }
        }

        [Fact]
        public void Test_RangeMutationsAndClearResolveImplicitCellAddressesWithoutMutatingDryRun() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            ExcelGridRow row = grid.AppendRow();
            row.Append(new ExcelGridCell { ValueText = "A", ValueType = ExcelCellValueType.String });
            row.Append(new ExcelGridCell { ValueText = "B", ValueType = ExcelCellValueType.String });

            ExcelStructuralMutationPlan plan = sheet.PlanCopyRange("A1:B1", "C1");
            Assert.Equal(2, Assert.Single(plan.Impacts, impact => impact.Category == "cells").ItemCount);
            Assert.Null(row.RowIndex);
            Assert.All(row.Cells(), cell => Assert.Null(cell.Reference));

            plan.Apply();
            Assert.Equal("A", sheet.Cell(1, 3).GetValue<string>());
            Assert.Equal("B", sheet.Cell(1, 4).GetValue<string>());

            ExcelGridRow implicitRow = grid.AppendRow();
            implicitRow.Append(new ExcelGridCell { ValueText = "clear", ValueType = ExcelCellValueType.String });
            implicitRow.Append(new ExcelGridCell { ValueText = "keep", ValueType = ExcelCellValueType.String });
            sheet.Range("A2:A2").Clear(ExcelClearOptions.Values);
            Assert.Null(implicitRow.Cells()[0].ValueText);
            Assert.Equal("keep", implicitRow.Cells()[1].ValueText);

            sheet.InsertCells("A2:A2", ExcelCellShiftDirection.Right);
            Assert.Equal("keep", sheet.Cell(2, 3).GetValue<string>());
        }

        private static ExcelChartData CreateModernChartData(int count) {
            string[] categories = Enumerable.Range(1, count).Select(index => "Item " + index).ToArray();
            double[] values = Enumerable.Range(1, count).Select(index => (double)index).ToArray();
            return new ExcelChartData(categories, new[] { new ExcelChartSeries("Value", values) });
        }
    }
}
