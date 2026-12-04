using System.Diagnostics;
using System.Security;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
#if EXCEL_PERFORMANCE_EVIDENCE
        [Trait("Category", "Performance")]
        [Trait("Category", "ExcelPerformanceEvidence")]
#endif
        [Fact]
        public void FormulaFunctionSearch_RemainsLinearForMalformedQuotedAndBracketedTokens() {
#if EXCEL_PERFORMANCE_EVIDENCE
            const int quoteCount = 40_001;
            const int bracketCount = 40_000;
            const int functionCount = 10_000;
#else
            const int quoteCount = 65;
            const int bracketCount = 64;
            const int functionCount = 4;
#endif
            string[] hostileFormulas = {
                new string('\'', quoteCount) + "+SUM(A1)",
                new string('[', bracketCount) + "SUM(A1)",
                string.Concat(Enumerable.Repeat("LET(", functionCount)) + new string('\'', quoteCount) + "+SUM(A1)",
                string.Concat(Enumerable.Repeat("LAMBDA(", functionCount)) + new string('[', bracketCount) + "SUM(A1)"
            };
#if EXCEL_PERFORMANCE_EVIDENCE
            var stopwatch = Stopwatch.StartNew();
#endif
            foreach (string formula in hostileFormulas) {
                var cell = new ExcelFormulaCellInfo(
                    "Data",
                    "A1",
                    formula,
                    cachedValue: null,
                    isDirty: false,
                    isSupportedByOfficeIMO: false,
                    unsupportedReason: "Malformed security fixture");

                Assert.Empty(ExcelSheet.SearchFormulaCells(
                    new[] { cell },
                    new ExcelFormulaSearchOptions { Function = "SUM" },
                    Array.Empty<string>()));
            }
#if EXCEL_PERFORMANCE_EVIDENCE
            stopwatch.Stop();
#endif

#if EXCEL_PERFORMANCE_EVIDENCE
            Assert.True(
                stopwatch.Elapsed < TimeSpan.FromSeconds(3),
                $"Malformed formula scans exceeded the linear-time budget: {stopwatch.Elapsed}.");
#endif

            var legitimate = new ExcelFormulaCellInfo(
                "Data",
                "A1",
                "'Sales 2026'!SUM(A1)+Table1['#Data]",
                cachedValue: null,
                isDirty: false,
                isSupportedByOfficeIMO: false,
                unsupportedReason: "Search-only fixture");
            Assert.Single(ExcelSheet.SearchFormulaCells(
                new[] { legitimate },
                new ExcelFormulaSearchOptions { Function = "SUM" },
                Array.Empty<string>()));
        }

        [Fact]
        public async Task QueryBackedTable_TracksExactAuthoredPartAcrossConnectionIdCollision() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet importedSheet = original.AddSheet("Imported");
            importedSheet.Cell(1, 1).SetValue("Value");
            importedSheet.AddTable(
                "A1:A1",
                hasHeader: true,
                name: "ImportedResults",
                style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                TableDefinitionPart importedTablePart = Assert.Single(
                    package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts);
                QueryTablePart importedQueryPart = importedTablePart.AddNewPart<QueryTablePart>();
                importedQueryPart.QueryTable = new QueryTable {
                    Name = "ImportedResults",
                    ConnectionId = 1U
                };
                importedQueryPart.QueryTable.Save();
            });

            ExcelSheet authoredSheet = document.AddSheet("Authored");
            ExcelQueryBackedTableInfo authored = document.AddQueryBackedTable(
                new ExcelQueryBackedTableOptions {
                    ConnectionName = "TrustedQuery",
                    WorksheetName = authoredSheet.Name,
                    TableName = "TrustedResults",
                    ColumnNames = new[] { "Value" }
                });
            Assert.Equal(1U, authored.ConnectionId);

            ExcelQueryBackedTableInfo imported = document.GetQueryBackedTables()
                .Single(item => item.TableName == "ImportedResults");
            Assert.True(imported.IsImported);
            Assert.False(document.GetQueryBackedTables()
                .Single(item => item.TableName == authored.TableName).IsImported);

            var host = new StubQueryHost(new ExcelQueryExecutionResult(
                new[] { "Value" },
                new IReadOnlyList<object?>[] { new object?[] { "unsafe" } }));
            await Assert.ThrowsAsync<SecurityException>(() => document.RefreshQueryAsync(
                imported.TableName,
                host,
                new ExcelQueryExecutionPolicy { AllowExecution = true }));
            Assert.Equal(0, host.CallCount);
        }

        [Fact]
        public void PackageWorksheetCopy_EnforcesInCellImageCountAndByteBudgets() {
            using var sourceDocument = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = sourceDocument.AddSheet("Images");
            source.SetInCellImage(1, 1, TinyPng, altText: "Shared A");
            source.Cell(1, 2).SetValue("placeholder");
            ExcelGridCell first = ExcelWorksheetScan.Cells(source.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "A1");
            ExcelGridCell second = ExcelWorksheetScan.Cells(source.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B1");
            second.ValueText = first.ValueText;
            second.ValueType = first.ValueType;
            second.ValueMetadataIndex = first.ValueMetadataIndex;
            second.InlineString = default;
            source.MarkRequiresSavePreparation();

            AssertPackageImageCopyRejected(
                sourceDocument,
                new ExcelWorksheetCopyOptions {
                    CopyMode = ExcelWorksheetCopyMode.Package,
                    MaxInCellImages = 1
                },
                "in-cell image limit");
            AssertPackageImageCopyRejected(
                sourceDocument,
                new ExcelWorksheetCopyOptions {
                    CopyMode = ExcelWorksheetCopyMode.Package,
                    MaxTotalInCellImageBytes = TinyPng.LongLength
                },
                "aggregate in-cell image limit");
            AssertPackageImageCopyRejected(
                sourceDocument,
                new ExcelWorksheetCopyOptions {
                    CopyMode = ExcelWorksheetCopyMode.Package,
                    MaxInCellImageBytes = TinyPng.LongLength - 1L
                },
                "In-cell image payloads");

            var sameWorkbookOptions = new ExcelWorksheetCopyOptions {
                CopyMode = ExcelWorksheetCopyMode.Package,
                MaxInCellImages = 1
            };
            Assert.Throws<InvalidOperationException>(() => sourceDocument.CopyWorksheetFrom(
                sourceDocument,
                "Images",
                "RejectedCopy",
                ExcelSheetNameValidationMode.Sanitize,
                sameWorkbookOptions));
            Assert.Single(sourceDocument.Sheets);

            Assert.Throws<InvalidOperationException>(() => sourceDocument.MergeWorkbookFrom(
                sourceDocument,
                new ExcelWorkbookMergeOptions {
                    CopyMode = ExcelWorksheetCopyMode.Package,
                    SheetNames = new[] { "Images" },
                    SheetNamePrefix = "Rejected ",
                    MaxInCellImages = 1
                }));
            Assert.Single(sourceDocument.Sheets);
        }

        [Fact]
        public void WorkbookMerge_ReusesSharedInCellImagePartsAcrossSheets() {
            using var sourceDocument = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = sourceDocument.AddSheet("First");
            source.SetInCellImage(1, 1, TinyPng, altText: "Shared");
            sourceDocument.CopyWorksheet("First", "Second");

            using var targetDocument = ExcelDocument.Create(new MemoryStream());
            targetDocument.AddSheet("Existing");
            targetDocument.MergeWorkbookFrom(sourceDocument, new ExcelWorkbookMergeOptions {
                CopyMode = ExcelWorksheetCopyMode.Package,
                SheetNames = new[] { "First", "Second" }
            });

            using (var snapshot = SdkPackageSnapshot.Open(targetDocument)) {
                ExtendedPart relationships = snapshot.WorkbookPart.Parts
                    .Select(pair => pair.OpenXmlPart)
                    .OfType<ExtendedPart>()
                    .Single(part => part.RelationshipType.EndsWith("/richValueRel", StringComparison.Ordinal));
                Assert.Single(relationships.Parts);
            }
            Assert.Single(targetDocument.GetSheet("First").GetInCellImages());
            Assert.Single(targetDocument.GetSheet("Second").GetInCellImages());
        }

        [Fact]
        public void CellSmartTagMutation_DoesNotRemoveAnUnrelatedParent() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(2, 1).SetValue("delete");
            const string extensionNamespace = "urn:officeimo:untrusted-extension";
            var unrelatedParent = new OpenXmlUnknownElement(
                string.Empty,
                "cellSmartTags",
                extensionNamespace);
            var preservedChild = new OpenXmlUnknownElement(
                string.Empty,
                "preserved",
                extensionNamespace);
            var fakeSmartTag = new OpenXmlUnknownElement(
                string.Empty,
                "cellSmartTag",
                extensionNamespace);
            fakeSmartTag.SetAttribute(new OpenXmlAttribute(
                string.Empty,
                "r",
                string.Empty,
                "A2"));
            unrelatedParent.Append(preservedChild, fakeSmartTag);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet.Append(unrelatedParent));
            ExcelSheet sheet = document.Sheets.Single();

            sheet.DeleteCells("A2", ExcelCellShiftDirection.Up);

            using var snapshot = SdkPackageSnapshot.Open(document);
            Worksheet worksheet = snapshot.Worksheet("Data").Worksheet;
            OpenXmlElement savedParent = Assert.Single(worksheet.Descendants(),
                element => element.LocalName == "cellSmartTags" && element.NamespaceUri == extensionNamespace);
            Assert.Same(worksheet, savedParent.Parent);
            Assert.Contains(savedParent.ChildElements, child => child.LocalName == "preserved");
            Assert.Contains(savedParent.ChildElements, child => child.LocalName == "cellSmartTag");
        }

        private static void AssertPackageImageCopyRejected(
            ExcelDocument sourceDocument,
            ExcelWorksheetCopyOptions options,
            string expectedMessage) {
            using var targetDocument = ExcelDocument.Create(new MemoryStream());
            targetDocument.AddSheet("Existing");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                targetDocument.CopyWorksheetFrom(
                    sourceDocument,
                    "Images",
                    "Copied",
                    ExcelSheetNameValidationMode.Sanitize,
                    options));

            Assert.Contains(expectedMessage, exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Single(targetDocument.Sheets);
            Assert.Equal("Existing", targetDocument.Sheets[0].Name);
        }
    }
}
