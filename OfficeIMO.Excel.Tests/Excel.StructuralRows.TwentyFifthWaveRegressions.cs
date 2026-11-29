using System.Diagnostics;
using DocumentFormat.OpenXml;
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
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet data = CreatePivotSheet(document);
            document.AddSheet("Other");
            WorksheetSource source = Assert.Single(
                data.WorksheetPart.PivotTableParts).PivotTableCacheDefinitionPart!
                .PivotCacheDefinition!.CacheSource!.WorksheetSource!;
            source.Reference = null;
            source.Sheet = null;
            source.Name = "PivotSource";
            var globalName = new DefinedName("'Data'!$A$5:$B$7") {
                Name = "PivotSource"
            };
            var otherLocalName = new DefinedName("$A$2:$B$3") {
                Name = "PivotSource",
                LocalSheetId = 1U
            };
            document.WorkbookRoot.DefinedNames = new DefinedNames(
                globalName,
                otherLocalName);

            data.DeleteRows(2);

            Assert.Equal("'Data'!$A$4:$B$6", globalName.Text);
            Assert.Equal("$A$2:$B$3", otherLocalName.Text);
        }

        [Fact]
        public void Test_StructuralRows_PreservesActiveCellIdForSingleCellSelections() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            var selection = new Selection {
                ActiveCell = "B6",
                ActiveCellId = 1U,
                SequenceOfReferences = new ListValue<StringValue> {
                    InnerText = "A3 B6"
                }
            };
            var views = new SheetViews(
                new SheetView(selection) { WorkbookViewId = 0U });
            SheetData sheetData = sheet.WorksheetPart.Worksheet.GetFirstChild<SheetData>()!;
            sheet.WorksheetPart.Worksheet.InsertBefore(views, sheetData);

            sheet.InsertRows(4);

            Assert.Equal("B7", selection.ActiveCell!.Value);
            Assert.Equal("A3 B7", selection.SequenceOfReferences!.InnerText);
            Assert.Equal(1U, selection.ActiveCellId!.Value);
        }
    }
}
