using System.Security;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public async Task Test_QueryBackedTable_RequiresExplicitHostPolicyAndRefreshesTransactionally() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.QueryBackedTable.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                ExcelQueryBackedTableInfo source = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                    ConnectionName = "SalesQuery",
                    CommandText = "trusted-command",
                    WorksheetName = sheet.Name,
                    StartCell = "B3",
                    TableName = "SalesResults",
                    ColumnNames = new[] { "Region", "Amount" }
                });
                Assert.False(source.IsImported);
                Assert.Equal("B3:C3", source.Range);
                TableDefinitionPart initialTablePart = sheet.SdkWorksheetPart().TableDefinitionParts.Single();
                QueryTableFields initialFields = initialTablePart.QueryTableParts.Single().QueryTable!
                    .QueryTableRefresh!.QueryTableFields!;
                Assert.Equal(new[] { "Region", "Amount" }, initialFields.Elements<QueryTableField>()
                    .Select(field => field.Name!.Value).ToArray());
                Assert.Equal(
                    initialFields.Elements<QueryTableField>().Select(field => field.Id!.Value),
                    initialTablePart.Table!.TableColumns!.Elements<TableColumn>()
                        .Select(column => column.QueryTableFieldId!.Value));
                ExcelFeatureFinding queryFeature = Assert.Single(document.InspectFeatures().FindFeatures("Query-backed tables"));
                Assert.Equal(OfficeFeatureSupportLevel.PartiallyEditable, queryFeature.SupportLevel);
                Assert.Empty(document.InspectFeatures().FindFeatures("Connections and query tables"));
                var authoredErrors = document.ValidateDocument().ToArray();
                Assert.True(authoredErrors.Length == 0, string.Join(Environment.NewLine, authoredErrors.Select(error => $"{error.Description} at {error.Path ?? error.PartUri}")));

                var host = new StubQueryHost(new ExcelQueryExecutionResult(
                    new[] { "Territory", "Amount", "AsOf" },
                    new IReadOnlyList<object?>[] {
                        new object?[] { "East", 10d, new DateTime(2026, 1, 2) },
                        new object?[] { "West", 20d, new DateTime(2026, 1, 3) }
                    }));
                await Assert.ThrowsAsync<SecurityException>(() => document.RefreshQueryAsync(
                    source.ConnectionName,
                    host,
                    new ExcelQueryExecutionPolicy()));
                Assert.Equal(0, host.CallCount);

                ExcelQueryRefreshResult refreshed = await document.RefreshQueryAsync(
                    source.ConnectionName,
                    host,
                    new ExcelQueryExecutionPolicy { AllowExecution = true });
                Assert.Equal(2, refreshed.RowCount);
                Assert.Equal(3, refreshed.ColumnCount);
                Assert.Equal("B3:D5", refreshed.Range);
                Assert.Equal("Territory", sheet.Cell(3, 2).GetValue<string>());
                Assert.Equal("East", sheet.Cell(4, 2).GetValue<string>());
                Assert.Equal(20d, sheet.Cell(5, 3).GetValue<double>());
                TableDefinitionPart refreshedTablePart = sheet.SdkWorksheetPart().TableDefinitionParts.Single();
                QueryTableFields refreshedFields = refreshedTablePart.QueryTableParts.Single().QueryTable!
                    .QueryTableRefresh!.QueryTableFields!;
                Assert.Equal(new[] { "Territory", "Amount", "AsOf" }, refreshedFields.Elements<QueryTableField>()
                    .Select(field => field.Name!.Value).ToArray());
                Assert.Equal(
                    refreshedFields.Elements<QueryTableField>().Select(field => field.Id!.Value),
                    refreshedTablePart.Table!.TableColumns!.Elements<TableColumn>()
                        .Select(column => column.QueryTableFieldId!.Value));
                Assert.Empty(document.ValidateDocument());

                var oversized = new StubQueryHost(new ExcelQueryExecutionResult(
                    new[] { "Only" },
                    new IReadOnlyList<object?>[] { new object?[] { "one" }, new object?[] { "two" } }));
                await Assert.ThrowsAsync<InvalidOperationException>(() => document.RefreshQueryAsync(
                    source.TableName,
                    oversized,
                    new ExcelQueryExecutionPolicy { AllowExecution = true, MaximumRows = 1 }));
                Assert.Equal("B3:D5", sheet.GetTableRange(source.TableName));
                Assert.Equal("East", sheet.Cell(4, 2).GetValue<string>());
                document.Save();
            }

            using (ExcelDocument imported = ExcelDocument.Load(filePath)) {
                ExcelQueryBackedTableInfo source = Assert.Single(imported.GetQueryBackedTables());
                Assert.True(source.IsImported);
                var host = new StubQueryHost(new ExcelQueryExecutionResult(
                    new[] { "Region" },
                    new IReadOnlyList<object?>[] { new object?[] { "North" } }));
                await Assert.ThrowsAsync<SecurityException>(() => imported.RefreshQueryAsync(
                    source.ConnectionName,
                    host,
                    new ExcelQueryExecutionPolicy { AllowExecution = true }));
                Assert.Equal(0, host.CallCount);

                ExcelQueryRefreshResult refreshed = await imported.RefreshQueryAsync(
                    source.ConnectionName,
                    host,
                    new ExcelQueryExecutionPolicy { AllowExecution = true, AllowImportedCommands = true });
                Assert.Equal("B3:B4", refreshed.Range);
                Assert.Equal("North", imported["Data"].Cell(4, 2).GetValue<string>());
                var importedErrors = imported.ValidateDocument().ToArray();
                Assert.True(importedErrors.Length == 0, string.Join(Environment.NewLine, importedErrors.Select(error => $"{error.Description} at {error.Path ?? error.PartUri}")));
                Assert.True(imported.RemoveQueryBackedTable(source.ConnectionName, preserveTable: false));
                Assert.Empty(imported.GetQueryBackedTables());
                Assert.Null(imported["Data"].GetTableRange(source.TableName));
                Assert.Equal("North", imported["Data"].Cell(4, 2).GetValue<string>());
                var removedErrors = imported.ValidateDocument().ToArray();
                Assert.True(removedErrors.Length == 0, string.Join(Environment.NewLine, removedErrors.Select(error => $"{error.Description} at {error.Path ?? error.PartUri}")));
            }
        }

        [Fact]
        public async Task Test_QueryBackedTable_CancellationStopsLazyMaterializationBeforeMutation() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelQueryBackedTableInfo source = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "LazyQuery",
                WorksheetName = sheet.Name,
                TableName = "LazyResults",
                ColumnNames = new[] { "Value" }
            });
            using var cancellation = new CancellationTokenSource();
            IEnumerable<IReadOnlyList<object?>> Rows() {
                yield return new object?[] { "first" };
                cancellation.Cancel();
                yield return new object?[] { "second" };
            }
            var host = new StubQueryHost(new ExcelQueryExecutionResult(new[] { "Value" }, Rows()));

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => document.RefreshQueryAsync(
                source.ConnectionName,
                host,
                new ExcelQueryExecutionPolicy { AllowExecution = true },
                cancellation.Token));
            Assert.Equal("A1:A1", sheet.GetTableRange(source.TableName));
            Assert.Equal("Value", sheet.Cell(1, 1).GetValue<string>());

            var unsupported = new StubQueryHost(new ExcelQueryExecutionResult(
                new[] { "Value" },
                new IReadOnlyList<object?>[] { new object?[] { new object() } }));
            await Assert.ThrowsAsync<InvalidDataException>(() => document.RefreshQueryAsync(
                source.ConnectionName,
                unsupported,
                new ExcelQueryExecutionPolicy { AllowExecution = true }));
            Assert.Equal("A1:A1", sheet.GetTableRange(source.TableName));

            var headerOnly = new StubQueryHost(new ExcelQueryExecutionResult(
                new[] { "LongHeader" },
                Array.Empty<IReadOnlyList<object?>>()));
            await Assert.ThrowsAsync<InvalidOperationException>(() => document.RefreshQueryAsync(
                source.ConnectionName,
                headerOnly,
                new ExcelQueryExecutionPolicy { AllowExecution = true, MaximumCharacters = 5 }));
            Assert.Equal("A1:A1", sheet.GetTableRange(source.TableName));
        }

        [Fact]
        public async Task Test_QueryBackedTable_SnapshotsPolicyAndParticipatesInStructuralEdits() {
            using ExcelDocument created = ExcelDocument.Create();
            ExcelQueryBackedTableInfo source = created.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "SafeQuery",
                WorksheetName = created.AddSheet("Data").Name,
                TableName = "SafeResults",
                ColumnNames = new[] { "Name", "Value" }
            });
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                QueryTable queryTable = QueryTableOf(package, "Data");
                queryTable.QueryTableRefresh!.Append(new SortState { Reference = "A1:B1" });
                queryTable.Save();
            });
            ExcelSheet sheet = document["Data"];

            var host = new MutatingPolicyHost(new ExcelQueryExecutionResult(
                new[] { "Name", "Value" },
                new IReadOnlyList<object?>[] { new object?[] { "kept", 1d } }));
            ExcelQueryRefreshResult refreshed = await document.RefreshQueryAsync(
                source.ConnectionName,
                host,
                new ExcelQueryExecutionPolicy { AllowExecution = true, AllowImportedCommands = true, MaximumRows = 1 });
            Assert.Equal(1, refreshed.RowCount);

            sheet.InsertRows(1, 2);
            Assert.Equal("A3:B4", sheet.GetTableRange(source.TableName));
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Equal("A3:B3", QueryTableOf(snapshot.Document, "Data").QueryTableRefresh!.SortState!.Reference!.Value);
            }
            Assert.Empty(document.ValidateDocument());
        }

        /// <summary>The query table behind the single table on <paramref name="sheetName"/> in an SDK package.</summary>
        private static QueryTable QueryTableOf(SpreadsheetDocument package, string sheetName) =>
            QueryBackedTableWorksheet(package, sheetName).TableDefinitionParts.Single().QueryTableParts.Single().QueryTable!;

        private static WorksheetPart QueryBackedTableWorksheet(SpreadsheetDocument package, string sheetName) {
            WorkbookPart workbookPart = package.WorkbookPart!;
            Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == sheetName);
            return (WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!);
        }

        [Fact]
        public async Task Test_QueryBackedTable_RejectsOccupiedExpansionAndRefreshesSharedConnectionsByTable() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet firstSheet = document.AddSheet("First");
            ExcelSheet secondSheet = document.AddSheet("Second");
            ExcelQueryBackedTableInfo first = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "SharedQuery",
                WorksheetName = firstSheet.Name,
                TableName = "FirstResults",
                ColumnNames = new[] { "Value" }
            });
            ExcelQueryBackedTableInfo second = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "TemporaryQuery",
                WorksheetName = secondSheet.Name,
                TableName = "SecondResults",
                ColumnNames = new[] { "Value" }
            });

            firstSheet.Cell(2, 2).Value("protected");
            var growing = new StubQueryHost(new ExcelQueryExecutionResult(
                new[] { "Value", "Extra" },
                new IReadOnlyList<object?>[] { new object?[] { "new", "collision" } }));
            await Assert.ThrowsAsync<InvalidOperationException>(() => document.RefreshQueryAsync(
                first.TableName,
                growing,
                new ExcelQueryExecutionPolicy { AllowExecution = true }));
            Assert.Equal("protected", firstSheet.Cell(2, 2).GetValue<string>());
            Assert.Equal("A1:A1", firstSheet.GetTableRange(first.TableName));

            using ExcelDocument shared = SdkPackageSnapshot.EditAndLoad(document, package => {
                QueryTable secondQueryTable = QueryTableOf(package, "Second");
                secondQueryTable.ConnectionId = first.ConnectionId;
                secondQueryTable.Save();
                ConnectionsPart editedConnections = package.WorkbookPart!.ConnectionsPart!;
                editedConnections.Connections!.Elements<Connection>()
                    .Single(connection => connection.Id!.Value == second.ConnectionId).Remove();
                editedConnections.Connections.Save();
            });

            var host = new RecordingQueryHost();
            IReadOnlyList<ExcelQueryRefreshResult> refreshed = await shared.RefreshQueriesAsync(
                host,
                new ExcelQueryExecutionPolicy { AllowExecution = true, AllowImportedCommands = true });
            Assert.Equal(2, refreshed.Count);
            Assert.Equal(new[] { "FirstResults", "SecondResults" }, host.TableNames.OrderBy(name => name).ToArray());
            Assert.Equal("FirstResults", shared["First"].Cell(2, 1).GetValue<string>());
            Assert.Equal("SecondResults", shared["Second"].Cell(2, 1).GetValue<string>());
            await Assert.ThrowsAsync<InvalidOperationException>(() => shared.RefreshQueryAsync(
                first.ConnectionName,
                host,
                new ExcelQueryExecutionPolicy { AllowExecution = true }));

            ExcelSheet mappedSheet = shared.AddSheet("Mapped");
            mappedSheet.Cell(1, 1).Value("Value");
            mappedSheet.Cell(2, 1).Value("kept");
            mappedSheet.AddTable("A1:A2", true, "MappedResults", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using ExcelDocument mapped = SdkPackageSnapshot.EditAndLoad(shared, package => {
                WorksheetPart firstWorksheet = QueryBackedTableWorksheet(package, "First");
                QueryTablePart worksheetConsumer = firstWorksheet.AddNewPart<QueryTablePart>();
                worksheetConsumer.QueryTable = (QueryTable)QueryTableOf(package, "First").CloneNode(true);
                worksheetConsumer.QueryTable.Save();
                Table mappedTable = QueryBackedTableWorksheet(package, "Mapped").TableDefinitionParts.Single().Table!;
                mappedTable.ConnectionId = first.ConnectionId;
                mappedTable.Save();
            });
            Assert.True(mapped.RemoveQueryBackedTable(first.TableName));
            Assert.True(mapped.RemoveQueryBackedTable(second.TableName));
            using (var snapshot = SdkPackageSnapshot.Open(mapped)) {
                Assert.Contains(snapshot.WorkbookPart.ConnectionsPart!.Connections!.Elements<Connection>(), connection =>
                    connection.Id?.Value == first.ConnectionId);
                Assert.Equal(first.ConnectionId, snapshot.Worksheet("Mapped").TableDefinitionParts.Single().Table!.ConnectionId!.Value);
            }
            Assert.Empty(mapped.ValidateDocument());
        }

        [Fact]
        public async Task Test_QueryBackedTable_DiscardsInFlightResultsForAReplacementBinding() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data");
            var options = new ExcelQueryBackedTableOptions {
                ConnectionName = "Pending", WorksheetName = "Data", TableName = "Results",
                CommandText = "same-command", ColumnNames = new[] { "Value" }
            };
            ExcelQueryBackedTableInfo original = document.AddQueryBackedTable(options);
            var host = new DeferredQueryHost();
            Task<ExcelQueryRefreshResult> refresh = document.RefreshQueryAsync("Results", host,
                new ExcelQueryExecutionPolicy { AllowExecution = true });

            Assert.True(document.RemoveQueryBackedTable("Results", preserveTable: false));
            ExcelQueryBackedTableInfo replacement = document.AddQueryBackedTable(options);
            Assert.Equal(original.ConnectionId, replacement.ConnectionId);
            host.Result.SetResult(new ExcelQueryExecutionResult(new[] { "Value" },
                new IReadOnlyList<object?>[] { new object?[] { "Old results" } }));

            await Assert.ThrowsAsync<InvalidOperationException>(() => refresh);
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
            Assert.Equal("A1:A1", Assert.Single(reopened.GetQueryBackedTables()).Range);
            Assert.True(string.IsNullOrEmpty(reopened["Data"].Cell(2, 1).GetValue<string>()));
        }

        [Fact]
        public async Task Test_QueryBackedTable_CompletesARefreshAcrossSaveAndReload() {
            using var storage = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(storage);
            document.AddSheet("Data");
            document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "Pending", WorksheetName = "Data", TableName = "Results",
                CommandText = "get-data", ColumnNames = new[] { "Value" }
            });
            var host = new DeferredQueryHost();
            Task<ExcelQueryRefreshResult> refresh = document.RefreshQueryAsync("Results", host,
                new ExcelQueryExecutionPolicy { AllowExecution = true });
            document.Save(storage, new ExcelSaveOptions { DisableFastPackageWriter = true });
            host.Result.SetResult(new ExcelQueryExecutionResult(new[] { "Value" },
                new IReadOnlyList<object?>[] { new object?[] { "Fresh" } }));

            Assert.Equal("A1:A2", (await refresh).Range);
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
            Assert.Equal("Fresh", reopened["Data"].Cell(2, 1).GetValue<string>());
        }

        [Fact]
        public async Task Test_QueryBackedTable_BulkRefreshDoesNotDispatchRemovedBindings() {
            using ExcelDocument document = ExcelDocument.Create();
            document.AddSheet("Data");
            var first = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "FirstQuery", WorksheetName = "Data", TableName = "FirstResults",
                CommandText = "first-command", ColumnNames = new[] { "Value" }
            });
            var second = document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "SecondQuery", WorksheetName = "Data", TableName = "SecondResults", StartCell = "C1",
                CommandText = "second-command", ColumnNames = new[] { "Value" }
            });
            var host = new DeferredQueryHost();
            Task<IReadOnlyList<ExcelQueryRefreshResult>> refresh = document.RefreshQueriesAsync(host,
                new ExcelQueryExecutionPolicy { AllowExecution = true });
            Assert.True(document.RemoveQueryBackedTable(second.TableName));
            host.Result.SetResult(new ExcelQueryExecutionResult(new[] { "Value" },
                new IReadOnlyList<object?>[] { new object?[] { "Fresh" } }));

            await Assert.ThrowsAsync<InvalidOperationException>(() => refresh);
            Assert.Equal(first.ConnectionName, Assert.Single(host.Requests).ConnectionName);
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
            Assert.Equal(first.TableName, Assert.Single(reopened.GetQueryBackedTables()).TableName);
            Assert.Equal("Fresh", reopened["Data"].Cell(2, 1).GetValue<string>());
        }

        [Fact]
        public void Test_QueryBackedTable_RejectsUnsupportedConnectionRootsWithoutAddingATable() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Existing");
            document.AddWorkbookConnectionMetadata("<connections/>");

            Assert.Throws<InvalidDataException>(() => document.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "Pending", WorksheetName = "Data", TableName = "Results",
                CommandText = "get-data", ColumnNames = new[] { "Value" }
            }));
            using var reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
            Assert.Empty(reopened.GetQueryBackedTables());
            Assert.Empty(reopened["Data"].GetTables());
            Assert.Equal("Existing", reopened["Data"].Cell(1, 1).GetValue<string>());
        }

        private sealed class DeferredQueryHost : IExcelQueryExecutionHost {
            internal TaskCompletionSource<ExcelQueryExecutionResult> Result { get; } =
                new(TaskCreationOptions.RunContinuationsAsynchronously);

            internal List<ExcelQueryExecutionRequest> Requests { get; } = new();

            public Task<ExcelQueryExecutionResult> ExecuteAsync(ExcelQueryExecutionRequest request, CancellationToken cancellationToken) {
                Requests.Add(request);
                return Result.Task;
            }
        }

        private sealed class StubQueryHost : IExcelQueryExecutionHost {
            private readonly ExcelQueryExecutionResult _result;

            internal StubQueryHost(ExcelQueryExecutionResult result) {
                _result = result;
            }

            internal int CallCount { get; private set; }

            public Task<ExcelQueryExecutionResult> ExecuteAsync(
                ExcelQueryExecutionRequest request,
                CancellationToken cancellationToken) {
                CallCount++;
                return Task.FromResult(_result);
            }
        }

        private sealed class MutatingPolicyHost : IExcelQueryExecutionHost {
            private readonly ExcelQueryExecutionResult _result;

            internal MutatingPolicyHost(ExcelQueryExecutionResult result) {
                _result = result;
            }

            public Task<ExcelQueryExecutionResult> ExecuteAsync(
                ExcelQueryExecutionRequest request,
                CancellationToken cancellationToken) {
                request.Policy.MaximumRows = 0;
                request.Policy.MaximumCells = 0;
                return Task.FromResult(_result);
            }
        }

        private sealed class RecordingQueryHost : IExcelQueryExecutionHost {
            internal List<string> TableNames { get; } = new List<string>();

            public Task<ExcelQueryExecutionResult> ExecuteAsync(
                ExcelQueryExecutionRequest request,
                CancellationToken cancellationToken) {
                TableNames.Add(request.TableName);
                return Task.FromResult(new ExcelQueryExecutionResult(
                    new[] { "Value" },
                    new IReadOnlyList<object?>[] { new object?[] { request.TableName } }));
            }
        }
    }
}
