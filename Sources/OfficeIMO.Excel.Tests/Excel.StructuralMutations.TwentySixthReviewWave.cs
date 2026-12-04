using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_TransactionRollback_InvalidatesSharedStringAndStyleCaches() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            using var cancellation = new CancellationTokenSource();

            Assert.ThrowsAny<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(token => {
                sheet.Cell(1, 1).SetValue("rollback-only");
                sheet.Cell(1, 2).SetValue(new DateTime(2026, 8, 1));
                cancellation.Cancel();
                token.ThrowIfCancellationRequested();
                return 2;
            }, new ExcelMutationPlanOptions(), cancellation.Token));

            sheet.Cell(1, 1).SetValue("rollback-only");
            sheet.Cell(1, 2).SetValue(new DateTime(2026, 8, 2));
            Assert.Empty(document.ValidateOpenXml());

            using var stream = new MemoryStream();
            document.Save(stream);
            stream.Position = 0;
            using ExcelDocument loaded = ExcelDocument.Load(stream);
            Assert.Equal("rollback-only", loaded["Data"].Cell(1, 1).GetValue<string>());
            Assert.Equal(new DateTime(2026, 8, 2),
                DateTime.FromOADate(loaded["Data"].Cell(1, 2).GetValue<double>()));
        }

        [Fact]
        public void Test_QueryBackedTable_CreationFailuresAreTransactional() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Existing");
            sheet.Cell(2, 1).SetValue("keep");
            sheet.AddTable("A1:A2", true, "ExistingTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(1, 3).SetValue("preserve");

            Assert.Throws<InvalidOperationException>(() => document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "OverlapQuery",
                WorksheetName = sheet.Name,
                StartCell = "A1",
                TableName = "OverlapResults",
                ColumnNames = new[] { "Changed" }
            }));
            Assert.Throws<ArgumentException>(() => document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "InvalidNameQuery",
                WorksheetName = sheet.Name,
                StartCell = "C1",
                TableName = "invalid table name",
                ColumnNames = new[] { "Changed" }
            }));

            Assert.Equal("Existing", sheet.Cell(1, 1).GetValue<string>());
            Assert.Equal("preserve", sheet.Cell(1, 3).GetValue<string>());
            Assert.Single(sheet.SdkWorksheetPart().TableDefinitionParts);
            Assert.Empty(document.GetQueryBackedTables());
            Assert.Null(document.SdkWorkbookPart().ConnectionsPart);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_FormulaSearch_SkipsStructuredReferenceTokens() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetFormula("Table1[SUM(]");
            sheet.Cell(2, 1).SetFormula("SUM(B1)");
            sheet.Cell(3, 1).SetFormula("Table1[[#Headers],[SUM(]]]");

            ExcelFormulaCellInfo match = Assert.Single(sheet.SearchFormulas(
                new ExcelFormulaSearchOptions { Function = "SUM" }));

            Assert.Equal("A2", match.CellReference);
        }

        [Fact]
        public void Test_RemoveWorksheet_PrunesUnusedOwnedQueryConnection() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddSheet("Keep");
            ExcelQueryBackedTableInfo query = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "DisposableQuery",
                CommandText = "sensitive-command",
                WorksheetName = sheet.Name,
                TableName = "DisposableResults",
                ColumnNames = new[] { "Value" },
                RefreshOnOpen = true
            });
            Assert.Contains(document.SdkWorkbookPart().ConnectionsPart!.Connections!.Elements<Connection>(),
                connection => connection.Id?.Value == query.ConnectionId);

            document.RemoveWorksheet(sheet.Name);

            Assert.Empty(document.GetQueryBackedTables());
            Assert.True(document.SdkWorkbookPart().ConnectionsPart == null
                || !document.SdkWorkbookPart().ConnectionsPart.Connections!.Elements<Connection>()
                    .Any(connection => connection.Id?.Value == query.ConnectionId));
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_RangeCriteria_TargetTableOwnedAutoFilter() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Name");
            sheet.Cell(1, 2).SetValue("Value");
            sheet.Cell(2, 1).SetValue("A");
            sheet.Cell(2, 2).SetValue(1d);
            sheet.Cell(3, 1).SetValue(string.Empty);
            sheet.Cell(3, 2).SetValue(2d);
            sheet.AddTable("A1:B3", true, "FilteredTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            ExcelAutoFilterInfo filterInfo = Assert.Single(sheet.GetAutoFilters(), filter => filter.IsTableFilter);

            sheet.Range(filterInfo.Range).AutoFilter().Column(0U).Blanks();
            sheet.Range(filterInfo.Range).AutoFilter().Column(1U).TopBottom(1);

            Assert.Null(sheet.SdkWorksheetPart().Worksheet.GetFirstChild<AutoFilter>());
            Table table = sheet.SdkWorksheetPart().TableDefinitionParts.Single().Table!;
            AutoFilter tableFilter = table.GetFirstChild<AutoFilter>()!;
            Assert.True(tableFilter.Elements<FilterColumn>().Single(column => column.ColumnId?.Value == 0U)
                .GetFirstChild<Filters>()!.Blank!.Value);
            Assert.Equal(1d, tableFilter.Elements<FilterColumn>().Single(column => column.ColumnId?.Value == 1U)
                .GetFirstChild<Top10>()!.Val!.Value);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public async Task Test_QueryBackedTable_RejectsNonFiniteNumbersBeforeMutation() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelQueryBackedTableInfo query = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "FiniteQuery",
                WorksheetName = sheet.Name,
                TableName = "FiniteResults",
                ColumnNames = new[] { "Value" }
            });

            foreach (object value in new object[] { double.NaN, double.PositiveInfinity, float.NegativeInfinity }) {
                var host = new StubQueryHost(new ExcelQueryExecutionResult(
                    new[] { "Value" },
                    new IReadOnlyList<object?>[] { new object?[] { value } }));
                await Assert.ThrowsAsync<InvalidDataException>(() => document.RefreshQueryAsync(
                    query.TableName,
                    host,
                    new ExcelQueryExecutionPolicy { AllowExecution = true }));
            }

            Assert.Equal("A1:A1", sheet.GetTableRange(query.TableName));
            Assert.Equal("Value", sheet.Cell(1, 1).GetValue<string>());
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_ModernChart_RemovePreservesSharedChartExRelationship() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet createdSheet = created.AddSheet("Dashboard");
            ExcelModernChart chart = createdSheet.AddModernChart(
                new ExcelChartData(
                    new[] { "A", "B" },
                    new[] { new ExcelChartSeries("Value", new[] { 1d, 2d }) }),
                1,
                1,
                ExcelModernChartType.Funnel,
                "Shared");
            ExcelChartDataRange dataRange = chart.DataRange!;
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                DrawingsPart editedDrawings = StructuralReviewWorksheet(package, "Dashboard").WorksheetPart!.DrawingsPart!;
                Xdr.OneCellAnchor original = editedDrawings.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>().Single();
                var duplicate = (Xdr.OneCellAnchor)original.CloneNode(true);
                Xdr.NonVisualDrawingProperties duplicateProperties = duplicate
                    .Descendants<Xdr.NonVisualDrawingProperties>().Single();
                duplicateProperties.Id = 99U;
                duplicateProperties.Name = "Shared modern chart copy";
                editedDrawings.WorksheetDrawing.Append(duplicate);
                editedDrawings.WorksheetDrawing.Save();
            });
            ExcelSheet sheet = document["Dashboard"];

            ExcelModernChart[] wrappers = sheet.ModernCharts.ToArray();
            Assert.Equal(2, wrappers.Length);
            wrappers[0].Remove();

            ExcelModernChart remaining = Assert.Single(sheet.ModernCharts);
            Assert.Equal("Shared", remaining.Title);
            Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.ExtendedChartParts);
            Assert.Equal("A", document[dataRange.SheetName]
                .Cell(dataRange.CategoryStartRow, dataRange.CategoryStartColumn).GetValue<string>());
            Assert.Empty(document.ValidateOpenXml());

            // Saving the snapshot re-reads the drawing, so take the wrapper again.
            Assert.Single(sheet.ModernCharts).Remove();
            Assert.Null(sheet.SdkWorksheetPart().DrawingsPart);
            Assert.Empty(document.ValidateOpenXml());
        }
    }
}
