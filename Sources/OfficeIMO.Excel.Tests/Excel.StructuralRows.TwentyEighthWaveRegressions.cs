using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesWorksheetRangeMetadata() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").Range("A5:B6").AutoFilter();
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
            Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            worksheet.Append(
                new IgnoredErrors(
                    new IgnoredError {
                        SequenceOfReferences = new ListValue<StringValue> { InnerText = "C5:C6" },
                        NumberStoredAsText = true
                    }),
                new Scenarios(
                    new Scenario(
                        new InputCells { CellReference = "D5" }) {
                        Name = "Plan",
                        Count = 1U
                    }),
                new CellWatches(
                    new CellWatch { CellReference = "E5" }),
                new RowBreaks(
                    new Break {
                        Id = 5U,
                        Min = 0U,
                        Max = 16_383U,
                        ManualPageBreak = true
                    }) {
                    Count = 1U,
                    ManualBreakCount = 1U
                });
            SheetData sheetData = worksheet.GetFirstChild<SheetData>()!;
            worksheet.InsertBefore(
                new SheetViews(
                    new SheetView(
                        new Selection {
                            ActiveCell = "F5",
                            SequenceOfReferences = new ListValue<StringValue> {
                                InnerText = "F5:F6"
                            }
                        }) {
                        WorkbookViewId = 0U
                    }),
                sheetData);
            });
            ExcelSheet sheet = document.GetSheet("Data");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            ExcelMutationImpact metadata = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "worksheet-range-metadata");
            Assert.True(metadata.ItemCount >= 6);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesQueryTableSortRanges() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            using ExcelDocument document = LoadWithQueryTableRefreshSortState(source, "A5:C10");
            ExcelSheet sheet = document.GetSheet("Data");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            ExcelMutationImpact sorts = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "query-table-sorts");
            Assert.Equal(1, sorts.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_QueryTableSortInspectionUsesChargedSnapshot() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            using ExcelDocument document = LoadWithQueryTableRefreshSortState(source, "A5:C10");
            ExcelSheet sheet = document.GetSheet("Data");
            // Isolate the semantic query-table scan from admission of the theme's and stylesheet's unloaded XML.
            LoadThemeAndStylesheetRoots(document);

            ExcelRowMutationPlan baseline = sheet.PlanInsertRows(5);
            ExcelRowMutationPlan bounded = sheet.PlanInsertRows(
                5,
                options: new ExcelMutationPlanOptions {
                    MaximumScannedElements = baseline.ScannedElements
                });

            Assert.Equal(baseline.ScannedElements, bounded.ScannedElements);
            Assert.Contains(
                bounded.Impacts,
                impact => impact.Category == "query-table-sorts"
                    && impact.ItemCount == 1);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesChartCacheInvalidation() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data");
            CreateChartOwner(source, "Summary");
            int cacheCount = 0;
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Sheet entry = package.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().First(item => item.Name?.Value == "Summary");
                var summaryPart = (WorksheetPart)package.WorkbookPart.GetPartById(entry.Id!.Value!);
                ChartPart chartPart = Assert.Single(summaryPart.DrawingsPart!.ChartParts);
                C.Formula formula = chartPart.ChartSpace.Descendants<C.Formula>().First();
                formula.Text = "Summary!A1:A2";
                OpenXmlElement cache = formula.Parent is C.NumberReference
                    ? new C.NumberingCache()
                    : new C.StringCache();
                formula.Parent!.Append(cache);
                cacheCount = formula.Parent.ChildElements.Count(child => child is C.NumberingCache or C.StringCache);
            });
            ExcelSheet data = document.GetSheet("Data");

            ExcelRowMutationPlan plan = data.PlanInsertRows(5);

            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "drawings" && impact.ItemCount >= 1);
            using SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document);
            C.Formula plannedFormula = Assert.Single(snapshot.Worksheet("Summary").DrawingsPart!.ChartParts)
                .ChartSpace.Descendants<C.Formula>().First();
            Assert.Equal("Summary!A1:A2", plannedFormula.Text);
            Assert.Equal(cacheCount, plannedFormula.Parent!.ChildElements.Count(child => child is C.NumberingCache or C.StringCache));
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanDoesNotRegisterTransientSheetWrappers() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = document.AddSheet("Data");
            document.AddSheet("Summary");
            document.AddSheet("Archive");
            // The first plan opens the package of the new workbook, which registers the sheets nobody holds once.
            data.PlanInsertRows(5);
            int registeredBefore = document.RegisteredSheetWrapperCountForTests;

            for (int iteration = 0; iteration < 5; iteration++) {
                data.PlanInsertRows(5);
            }

            Assert.Equal(
                registeredBefore,
                document.RegisteredSheetWrapperCountForTests);
        }

        /// <summary>Parses the workbook's theme and stylesheet parts so a later scan does not admit their XML.</summary>
        private static void LoadThemeAndStylesheetRoots(ExcelDocument document) {
            ExcelPartRef workbook = document.WorkbookPartRoot;
            foreach (ExcelPartKind kind in new[] { ExcelPartKind.Theme, ExcelPartKind.WorkbookStyles }) {
                ExcelPartRef part = workbook.FirstPartOfKind(kind);
                if (part.Exists) _ = part.Root;
            }
        }

        /// <summary>Loads a copy of the workbook with a query table on its only sheet whose refresh sort state covers <paramref name="reference"/>.</summary>
        private static ExcelDocument LoadWithQueryTableRefreshSortState(ExcelDocument document, string reference) =>
            SdkPackageSnapshot.EditAndLoad(document, package => {
                var sortState = new SortState(
                    new SortCondition {
                        Reference = reference.Replace(":C", ":A")
                    }) {
                    Reference = reference
                };
                var refresh = new QueryTableRefresh(
                    new QueryTableFields { Count = 0U },
                    sortState) {
                    MinimumVersion = (byte)0,
                    NextId = 1U
                };
                ConnectionsPart connectionsPart = package.WorkbookPart!.AddNewPart<ConnectionsPart>();
                connectionsPart.Connections = new Connections(
                    new Connection {
                        Id = 1U,
                        Name = "Query",
                        Type = 5U,
                        RefreshedVersion = 7
                    });
                QueryTablePart part = package.WorkbookPart.WorksheetParts.Single().AddNewPart<QueryTablePart>();
                part.QueryTable = new QueryTable(refresh) {
                    Name = "Query",
                    ConnectionId = 1U
                };
            });
    }
}
