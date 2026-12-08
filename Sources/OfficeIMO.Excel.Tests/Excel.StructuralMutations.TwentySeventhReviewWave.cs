using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralInsertion_RejectsVmlNoteEndpointsAtWorksheetLimits() {
            using (var created = ExcelDocument.Create(new MemoryStream())) {
                created.AddSheet("Columns").SetComment(1, 2, "Keep", author: "Tester");
                using var document = EditSheetPartAndLoad(created, "Columns", part =>
                    SetCommentVmlAnchor(Assert.Single(part.VmlDrawingParts), "16382, 15, 0, 2, 16383, 15, 3, 4"));
                ExcelSheet sheet = document["Columns"];

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                    () => sheet.InsertColumnsTransactional(ExcelA1.MaxColumns - 1));

                Assert.Contains("comment note anchor", exception.Message, StringComparison.OrdinalIgnoreCase);
                Assert.True(sheet.HasComment(1, 2));
            }

            using (var created = ExcelDocument.Create(new MemoryStream())) {
                created.AddSheet("Rows").SetComment(1, 2, "Keep", author: "Tester");
                using var document = EditSheetPartAndLoad(created, "Rows", part =>
                    SetCommentVmlAnchor(Assert.Single(part.VmlDrawingParts), $"1, 15, {ExcelA1.MaxRows - 2}, 2, 4, 15, {ExcelA1.MaxRows - 1}, 4"));
                ExcelSheet sheet = document["Rows"];

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                    () => sheet.InsertRows(ExcelA1.MaxRows - 1));

                Assert.Contains("comment note anchor", exception.Message, StringComparison.OrdinalIgnoreCase);
                Assert.True(sheet.HasComment(1, 2));
            }
        }

        [Fact]
        public void Test_NamedStyleApplication_CancellationRollsBackPartialRange() {
            // Another thread cancels once the first cell carries the style. When the whole range is
            // styled before that thread runs, the attempt proves nothing, so retry on a new document.
            for (int attempt = 0; attempt < 5; attempt++) {
                if (CancelNamedStyleApplicationAfterFirstCell()) return;
            }

            Assert.Fail("Cancellation never landed while the named style was being applied.");
        }

        // The watcher reads the cell without the document lock while the apply rewrites it; a read that loses
        // that race is a miss to retry, not a failure.
        private static uint ObservedStyle(ExcelGridCell cell) {
            try {
                return cell.StyleIndex ?? 0U;
            } catch (NullReferenceException) {
                return 0U;
            }
        }

        private static bool CancelNamedStyleApplicationAfterFirstCell() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Style source");
            sheet.Cell(1, 1).FillColor(global::OfficeIMO.OfficeColor.Parse("C6EFCE"));
            sheet.DefineNamedStyle("Input", 1, 1);
            sheet.Cell(1, 26).Value("Probe");
            sheet.ApplyNamedStyle("Input", "Z1:Z1");
            uint appliedStyle = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "Z1").StyleIndex!.Value;
            sheet.Cell(1, 2).Value("Keep");
            ExcelGridCell observed = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B1");
            uint originalStyle = observed.StyleIndex ?? 0U;
            using var cancellation = new CancellationTokenSource();
            using var ready = new ManualResetEventSlim();
            using var finished = new ManualResetEventSlim();
            var canceller = new Thread(() => {
                ready.Set();
                while (ObservedStyle(observed) != appliedStyle) {
                    if (finished.IsSet) return;
                    Thread.Yield();
                }
                cancellation.Cancel();
            }) { IsBackground = true };
            canceller.Start();
            ready.Wait();

            bool cancelled = false;
            try {
                sheet.ApplyNamedStyle("Input", "B1:XFD2", maximumCells: 40_000, cancellation.Token);
            } catch (OperationCanceledException) {
                cancelled = true;
            } finally {
                // The canceller must stop before the token source and events are disposed.
                finished.Set();
                Assert.True(canceller.Join(TimeSpan.FromSeconds(5)));
            }

            if (!cancelled) return false;

            ExcelGridCell restored = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B1");
            Assert.Equal(originalStyle, restored.StyleIndex ?? 0U);
            Assert.DoesNotContain(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()),
                cell => cell.Reference == "XFD1");
            Assert.Empty(document.StructuralFindings());
            return true;
        }

        [Fact]
        public void Test_ModernCharts_RejectNonFiniteValuesBeforeMutation() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Dashboard");
            foreach (double value in new[] { double.NaN, double.PositiveInfinity, double.NegativeInfinity }) {
                var invalid = new ExcelChartData(
                    new[] { "A" },
                    new[] { new ExcelChartSeries("Value", new[] { value }) });
                Assert.Throws<ArgumentException>(() => sheet.AddModernChart(
                    invalid,
                    1,
                    1,
                    ExcelModernChartType.Funnel));
            }
            Assert.Empty(sheet.ModernCharts);
            Assert.Single(document.Sheets);

            ExcelModernChart chart = sheet.AddModernChart(
                new ExcelChartData(
                    new[] { "A" },
                    new[] { new ExcelChartSeries("Value", new[] { 1d }) }),
                1,
                1,
                ExcelModernChartType.Funnel);
            ExcelChartDataRange originalRange = chart.DataRange!;
            Assert.Throws<ArgumentException>(() => chart.UpdateData(new ExcelChartData(
                new[] { "A" },
                new[] { new ExcelChartSeries("Value", new[] { double.NaN }) })));

            Assert.Equal(originalRange.StartRow, chart.DataRange!.StartRow);
            Assert.Equal(1d, document[originalRange.SheetName]
                .Cell(originalRange.CategoryStartRow, originalRange.SeriesStartColumn).GetValue<double>());
            Assert.Empty(document.StructuralFindings());
        }

        [Fact]
        public void Test_QueryBackedTable_SchemaChangesSynchronizeNativeFields() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelQueryBackedTableInfo source = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "SchemaQuery",
                WorksheetName = sheet.Name,
                TableName = "SchemaResults",
                ColumnNames = new[] { "A", "B" }
            });

            sheet.SetTableSchema(source.TableName, new[] { "Renamed", "B", "Added" }, "A1:C1");
            AssertQueryFieldSchema(sheet, new[] { "Renamed", "B", "Added" });

            sheet.ResizeTable(source.TableName, "A1:B1");
            AssertQueryFieldSchema(sheet, new[] { "Renamed", "B" });
            Assert.Empty(document.StructuralFindings());
        }

        private static void AssertQueryFieldSchema(ExcelSheet sheet, string[] expectedNames) {
            TableDefinitionPart tablePart = Assert.Single(sheet.SdkWorksheetPart().TableDefinitionParts);
            TableColumn[] columns = tablePart.Table!.TableColumns!.Elements<TableColumn>().ToArray();
            QueryTableFields fields = Assert.Single(tablePart.QueryTableParts).QueryTable!
                .QueryTableRefresh!.QueryTableFields!;
            QueryTableField[] queryFields = fields.Elements<QueryTableField>().ToArray();
            Assert.Equal((uint)expectedNames.Length, fields.Count!.Value);
            Assert.Equal(expectedNames, queryFields.Select(field => field.Name!.Value));
            Assert.Equal(queryFields.Select(field => field.Id!.Value),
                columns.Select(column => column.QueryTableFieldId!.Value));
            Assert.Equal(columns.Select(column => column.Id!.Value),
                queryFields.Select(field => field.TableColumnId!.Value));
        }
    }
}
