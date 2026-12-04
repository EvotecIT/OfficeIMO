using System.Diagnostics;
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
        public void Test_StructuralRows_FormulaQuoteScanningRemainsLinear() {
#if EXCEL_PERFORMANCE_EVIDENCE
            const int quoteCount = 50_000;
#else
            const int quoteCount = 64;
#endif
            string quotedSheetName = "'" + new string('"', quoteCount) + "'";
            string formula = quotedSheetName + "!A5+\"A5\"+A5";
#if EXCEL_PERFORMANCE_EVIDENCE
            var stopwatch = Stopwatch.StartNew();
#endif

            string rewritten = ExcelSheet.RewriteFormulaReferencesOutsideStrings(
                formula,
                segment => segment.Replace("A5", "A6"));
#if EXCEL_PERFORMANCE_EVIDENCE
            stopwatch.Stop();
#endif

            Assert.Equal(quotedSheetName + "!A6+\"A5\"+A6", rewritten);
#if EXCEL_PERFORMANCE_EVIDENCE
            Assert.True(
                stopwatch.Elapsed < TimeSpan.FromSeconds(5),
                $"Formula scanning took {stopwatch.Elapsed}.");
#endif
        }

        [Fact]
        public void Test_StructuralRows_IgnoresMalformedImplicitCellsWithoutSharedFormulas() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet edited = document.AddSheet("Edited");
            edited.Cell(1, 1).SetValue("Keep");
            ExcelSheet malformed = document.AddSheet("Malformed");
            ExcelWorksheetGrid grid = malformed.GetOrCreateSheetData();
            ExcelGridRow row = grid.AppendRow();
            row.RowIndex = uint.MaxValue;
            row.Append(new ExcelGridCell {
                CellFormula = new ExcelGridFormula("A1") {
                    FormulaType = ExcelFormulaKind.Shared,
                    SharedIndex = 9U,
                    Reference = "A1:A1"
                }
            });

            edited.InsertRows(1);

            ExcelGridFormula formula = Assert.Single(ExcelWorksheetScan.CellFormulas(grid));
            Assert.Equal("A1", formula.Text);
        }

        [Fact]
        public void Test_StructuralRows_IgnoresSameNamedDefinitionsFromOtherSheetScopes() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet createdData = created.AddSheet("Data");
            createdData.Cell(1, 1).SetValue("Region");
            createdData.Cell(1, 2).SetValue("Sales");
            createdData.Cell(2, 1).SetValue("East");
            createdData.Cell(2, 2).SetValue(10);
            createdData.Cell(3, 1).SetValue("West");
            createdData.Cell(3, 2).SetValue(20);
            createdData.AddPivotTable("A1:B3", "E10", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) } });
            created.AddSheet("Other");
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == "Data");
                WorksheetSource source = Assert.Single(
                    ((WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!)).PivotTableParts).PivotTableCacheDefinitionPart!
                    .PivotCacheDefinition!.CacheSource!.WorksheetSource!;
                source.Reference = null;
                source.Sheet = null;
                source.Name = "PivotSource";
                workbookPart.Workbook.RemoveAllChildren<DefinedNames>();
                workbookPart.Workbook.InsertAfter(new DefinedNames(
                    new DefinedName("'Data'!$A$5:$B$7") {
                        Name = "PivotSource"
                    },
                    new DefinedName("$A$2:$B$3") {
                        Name = "PivotSource",
                        LocalSheetId = 1U
                    }), workbookPart.Workbook.Sheets);
            });
            ExcelSheet data = document["Data"];

            data.DeleteRows(2);

            DefinedName[] names = document.SdkWorkbookPart().Workbook.DefinedNames!.Elements<DefinedName>().ToArray();
            Assert.Equal("'Data'!$A$4:$B$6", names.Single(name => name.LocalSheetId == null).Text);
            Assert.Equal("$A$2:$B$3", names.Single(name => name.LocalSheetId?.Value == 1U).Text);
        }

        [Fact]
        public void Test_StructuralRows_PreservesActiveCellIdForSingleCellSelections() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                var selection = new Selection {
                    ActiveCell = "B6",
                    ActiveCellId = 1U,
                    SequenceOfReferences = new ListValue<StringValue> {
                        InnerText = "A3 B6"
                    }
                };
                var views = new SheetViews(
                    new SheetView(selection) { WorkbookViewId = 0U });
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                worksheet.RemoveAllChildren<SheetViews>();
                worksheet.InsertBefore(views, worksheet.GetFirstChild<SheetData>());
            });
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(4);

            Selection saved = Assert.Single(sheet.SdkWorksheetPart().Worksheet.Descendants<Selection>());
            Assert.Equal("B7", saved.ActiveCell!.Value);
            Assert.Equal("A3 B7", saved.SequenceOfReferences!.InnerText);
            Assert.Equal(1U, saved.ActiveCellId!.Value);
        }
    }
}
