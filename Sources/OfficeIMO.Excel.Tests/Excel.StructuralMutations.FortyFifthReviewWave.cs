using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_FormulaAuthoring_InvalidatesPreviouslyEvaluatedDependents() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Calc");
            ExcelSheet crossSheet = document.AddSheet("CrossSheet");
            sheet.Cell(2, 1).SetFormula("A1+1");
            crossSheet.Cell(1, 1).SetFormula("Calc!A1+1");
            ExcelGridCell dependent = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "A2");
            dependent.ValueText = "1";
            dependent.ValueType = ExcelCellValueType.Number;
            dependent.CellFormula!.CalculateCell = false;
            ExcelGridCell crossSheetDependent = ExcelWorksheetScan.Cells(crossSheet.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "A1");
            crossSheetDependent.ValueText = "1";
            crossSheetDependent.ValueType = ExcelCellValueType.Number;
            crossSheetDependent.CellFormula!.CalculateCell = false;
            document.MarkFormulaSheetRecalculated(
                sheet.WorksheetPart.Uri,
                document.CaptureFormulaInputMutationVersion());
            document.MarkFormulaSheetRecalculated(
                crossSheet.WorksheetPart.Uri,
                document.CaptureFormulaInputMutationVersion());

            Assert.All(sheet.GetFormulaCells().Concat(crossSheet.GetFormulaCells()), baseline => {
                Assert.True(baseline.State.HasFlag(ExcelFormulaState.Cached));
                Assert.False(baseline.State.HasFlag(ExcelFormulaState.Dirty));
            });

            sheet.Cell(1, 1).SetFormula("2+2");

            ExcelFormulaCellInfo authored = sheet.GetFormulaCells().Single(item => item.CellReference == "A1");
            ExcelFormulaCellInfo stale = sheet.GetFormulaCells().Single(item => item.CellReference == "A2");
            Assert.True(authored.State.HasFlag(ExcelFormulaState.Authored));
            Assert.True(authored.State.HasFlag(ExcelFormulaState.Deferred));
            Assert.False(authored.State.HasFlag(ExcelFormulaState.Dirty));
            Assert.True(stale.State.HasFlag(ExcelFormulaState.Dirty));
            Assert.True(stale.State.HasFlag(ExcelFormulaState.Deferred));
            Assert.False(stale.State.HasFlag(ExcelFormulaState.Evaluated));
            ExcelFormulaCellInfo crossSheetStale = Assert.Single(crossSheet.GetFormulaCells());
            Assert.True(crossSheetStale.State.HasFlag(ExcelFormulaState.Dirty));
            Assert.True(crossSheetStale.State.HasFlag(ExcelFormulaState.Deferred));
            Assert.False(crossSheetStale.State.HasFlag(ExcelFormulaState.Evaluated));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_ArrayFormulaAuthoring_ClearsOwnerAndSpillInCellImages(bool legacy) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Images");
            sheet.SetInCellImage(1, 1, TinyPng, altText: "Owner");
            sheet.SetInCellImage(1, 2, TinyPng, altText: "Spill");

            if (legacy) sheet.SetLegacyArrayFormula("A1:B1", "{1,2}");
            else sheet.SetArrayFormula("A1:B1", "{1,2}");

            Assert.Empty(sheet.GetInCellImages());
            Assert.All(
                ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData())
                    .Where(cell => cell.Reference is "A1" or "B1"),
                cell => Assert.Null(cell.ValueMetadataIndex));
            Assert.Empty(document.ValidateOpenXml());
        }

        [Theory]
        [InlineData("modern")]
        [InlineData("legacy")]
        [InlineData("imported-cache")]
        public void Test_RejectedFormulaPrefixExpansion_PreservesExistingInCellImages(string entryPoint) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Images");
            sheet.SetInCellImage(1, 1, TinyPng, altText: "Owner");
            sheet.SetInCellImage(1, 2, TinyPng, altText: "Spill");
            string formula = "TEXTJOIN(\"\",FALSE,\"" + new string('x', 8190 - "TEXTJOIN(\"\",FALSE,\"\")".Length) + "\")";
            Assert.Throws<ArgumentException>(() => {
                if (entryPoint == "modern") sheet.SetArrayFormula("A1:B1", formula);
                else if (entryPoint == "legacy") sheet.SetLegacyArrayFormula("A1:B1", formula);
                else sheet.CellFormulaWithTextCache(1, 1, formula, "replacement");
            });
            using var output = new MemoryStream(); document.Save(output); output.Position = 0;
            using var reopened = ExcelDocument.Load(output);
            var images = reopened.Sheets[0].GetInCellImages().OrderBy(i => i.CellReference).ToArray();
            Assert.Equal(new[] { "A1", "B1" }, images.Select(i => i.CellReference));
            Assert.Equal(new[] { "Owner", "Spill" }, images.Select(i => i.AltText));
            Assert.All(images, image => Assert.Equal(TinyPng, image.Bytes));
            Assert.Empty(reopened.Sheets[0].GetFormulaCells());
            Assert.Empty(reopened.ValidateOpenXml());
        }

        [Fact]
        public void Test_FormulaInspection_BoundsUnloadedCellMetadataBeforeMaterialization() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Calc");
            sheet.Cell(1, 1).SetFormula("1+1");
            ExcelPartRef metadataPart = document.WorkbookPartRoot.AddNewPart(ExcelPartKind.CellMetadata);
            using (var payload = new MemoryStream(new byte[16 * 1024 * 1024 + 1], writable: false)) {
                metadataPart.Feed(payload);
            }

            InvalidDataException exception = Assert.Throws<InvalidDataException>(sheet.GetFormulaCells);

            Assert.Contains("Cell metadata exceeds", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.False(metadataPart.IsRootLoaded);
        }

        [Fact]
        public void Test_FileBackedValidationOwner_ObservesCancellationToken() {
            string path = Path.Combine(_directoryWithFiles, "FileBackedValidationCancellation.xlsx");
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Data").Cell(1, 1).SetValue("value");
                document.Save(path);
            }
            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();

            Assert.Throws<OperationCanceledException>(() =>
                ExcelDocument.ThrowIfOpenXmlValidationFails(
                    path,
                    new ExcelSaveOptions { ValidateOpenXml = true },
                    cancellation.Token));
        }

        [Theory]
        [InlineData(false, "A1:B3")]
        // The totals row is added below the data, so the filter still covers both data rows.
        [InlineData(true, "A1:B3")]
        public void Test_AutoFilterCriteria_UsesTableOwnershipWithoutExistingFilter(
            bool totalsRow,
            string expectedFilterRange) {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Name");
            sheet.Cell(1, 2).SetValue("Value");
            sheet.Cell(2, 1).SetValue("A");
            sheet.Cell(2, 2).SetValue(1);
            sheet.Cell(3, 1).SetValue("B");
            sheet.Cell(3, 2).SetValue(2);
            sheet.AddTable(
                "A1:B3",
                hasHeader: true,
                name: "Results",
                style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2,
                includeAutoFilter: false);
            if (totalsRow) {
                sheet.SetTableTotalsByName("Results", new Dictionary<string, ExcelTableTotalsFunction> {
                    ["Value"] = ExcelTableTotalsFunction.Sum
                });
            }

            sheet.ApplyAutoFilterBlankCriteria("A1:B3", 0U);

            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                WorksheetPart worksheetPart = snapshot.Worksheet(sheet.Name);
                Table table = Assert.Single(worksheetPart.TableDefinitionParts).Table!;
                Assert.Equal(expectedFilterRange, table.AutoFilter?.Reference?.Value);
                Assert.Single(table.AutoFilter!.Elements<FilterColumn>());
                Assert.Null(worksheetPart.Worksheet.GetFirstChild<AutoFilter>());
            }
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public async Task Test_ModernChartMutations_WaitForWorkbookWriter() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Dashboard");
            ExcelModernChart chart = sheet.AddModernChart(
                new ExcelChartData(
                    new[] { "A" },
                    new[] { new ExcelChartSeries("Value", new[] { 1d }) }),
                1,
                1,
                ExcelModernChartType.Funnel);
            ReaderWriterLockSlim workbookLock = document.EnsureLock();
            workbookLock.EnterWriteLock();
            Task<ExcelModernChart>? mutation = null;
            try {
                mutation = Task.Run(() => chart.SetTitle("Blocked title"));
                Assert.True(SpinWait.SpinUntil(
                    () => workbookLock.WaitingWriteCount > 0 || mutation.IsCompleted,
                    TimeSpan.FromSeconds(10)));
                Assert.False(mutation.IsCompleted);
            } finally {
                workbookLock.ExitWriteLock();
            }

            Assert.Same(chart, await mutation!);
            Assert.Equal("Blocked title", chart.Title);
        }

        [Fact]
        public async Task Test_PivotInteractionSnapshot_WaitsForWorkbookWriter() {
            using var document = ExcelDocument.Create(new MemoryStream());
            document.AddSheet("Data");

            IReadOnlyList<ExcelPivotInteractionInfo> interactions = await AssertWorkbookReadWaitsForWriter(
                document,
                document.GetPivotInteractions,
                "pivot interaction");

            Assert.Empty(interactions);
        }
    }
}
