using System.Reflection;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public async Task Test_QueryBackedTable_RefreshPreservesHeaderlessLayout() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelQueryBackedTableInfo source = created.AddQueryBackedTable(new ExcelQueryBackedTableOptions {
                ConnectionName = "HeaderlessQuery",
                WorksheetName = created.AddSheet("Data").Name,
                TableName = "HeaderlessResults",
                ColumnNames = new[] { "Region", "Amount" }
            });
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Table headerless = package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts.Single().Table!;
                headerless.HeaderRowCount = 0U;
                headerless.GetFirstChild<AutoFilter>()?.Remove();
            });
            ExcelSheet sheet = document.GetSheet("Data");

            var host = new StubQueryHost(new ExcelQueryExecutionResult(
                new[] { "Region", "Amount" },
                new IReadOnlyList<object?>[] {
                    new object?[] { "East", 10d },
                    new object?[] { "West", 20d }
                }));
            ExcelQueryRefreshResult refreshed = await document.RefreshQueryAsync(
                source.TableName,
                host,
                new ExcelQueryExecutionPolicy { AllowExecution = true, AllowImportedCommands = true });

            Assert.Equal("A1:B2", refreshed.Range);
            Table table = sheet.SdkWorksheetPart().TableDefinitionParts.Single().Table!;
            Assert.Equal(0U, table.HeaderRowCount!.Value);
            Assert.Null(table.GetFirstChild<AutoFilter>());
            Assert.Equal("East", sheet.Cell(1, 1).GetValue<string>());
            Assert.Equal(20d, sheet.Cell(2, 2).GetValue<double>());
            Assert.DoesNotContain(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()), cell =>
                cell.Reference == "A3");
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_FormulaSearch_SkipsSeparatelyQuotedThreeDimensionalQualifiers() {
            using var document = ExcelDocument.Create(new MemoryStream());
            document.AddSheet("SUM(A1)");
            document.AddSheet("Last Sheet");
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).SetFormula("'SUM(A1)':'Last Sheet'!B1");
            summary.Cell(2, 1).SetFormula("SUM(B1)");

            ExcelFormulaCellInfo match = Assert.Single(summary.SearchFormulas(
                new ExcelFormulaSearchOptions { Function = "SUM" }));

            Assert.Equal("A2", match.CellReference);
        }

        [Fact]
        public void Test_FileBackedEdit_UsesOwnerOnlyStagingFileOnUnix() {
#if NET6_0_OR_GREATER
            if (OperatingSystem.IsWindows()) return;
            string path = Path.Combine(_directoryWithFiles, "FileBackedPrivateStaging.xlsx");
            using (var created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).SetValue("private");
                created.Save(path);
            }

            using ExcelDocument document = ExcelDocument.OpenFileBacked(path);
            FieldInfo field = typeof(ExcelDocument).GetField(
                "_ownedOpenStream",
                BindingFlags.Instance | BindingFlags.NonPublic)!;
            FileStream staging = Assert.IsType<FileStream>(field.GetValue(document));
            const UnixFileMode accessBits = UnixFileMode.UserRead
                | UnixFileMode.UserWrite
                | UnixFileMode.UserExecute
                | UnixFileMode.GroupRead
                | UnixFileMode.GroupWrite
                | UnixFileMode.GroupExecute
                | UnixFileMode.OtherRead
                | UnixFileMode.OtherWrite
                | UnixFileMode.OtherExecute;

            Assert.Equal(
                UnixFileMode.UserRead | UnixFileMode.UserWrite,
                File.GetUnixFileMode(staging.Name) & accessBits);
#endif
        }
    }
}
