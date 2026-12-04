using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Xnsv = DocumentFormat.OpenXml.Office2021.Excel.NamedSheetViews;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_PreservesRelativeTableFormulaOffsetsAtFirstDataRow() {
            using var original = ExcelDocument.Create(new MemoryStream());
            ExcelSheet originalSheet = original.AddSheet("Data");
            originalSheet.Cell(1, 1).SetValue("Value");
            originalSheet.Cell(1, 2).SetValue("Result");
            originalSheet.Cell(2, 1).SetValue(10);
            originalSheet.Cell(3, 1).SetValue(20);
            originalSheet.AddTable(
                "A1:B3",
                hasHeader: true,
                name: "CalculatedData",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                Table edited = Assert.Single(GetWorksheetPartByName(package, "Data").TableDefinitionParts).Table;
                edited.Descendants<TableColumn>()
                    .Single(column => column.Name?.Value == "Result")
                    .Append(new CalculatedColumnFormula("A3+SUM(A3:A4)+$A$3"));
                edited.Save();
            });
            ExcelSheet sheet = document["Data"];
            void AssertTable(string reference, string formula) {
                using var snapshot = SdkPackageSnapshot.Open(document);
                Table table = Assert.Single(snapshot.Worksheet("Data").TableDefinitionParts).Table;
                Assert.Equal(reference, table.Reference!.Value);
                Assert.Equal(formula, Assert.Single(table.Descendants<CalculatedColumnFormula>()).Text);
            }

            sheet.InsertRows(2);

            AssertTable("A1:B4", "A3+SUM(A3:A4)+$A$4");

            sheet.DeleteRows(2);

            AssertTable("A1:B3", "A3+SUM(A3:A4)+$A$3");
        }

        [Fact]
        public void Test_StructuralRows_RemapsNamedSheetViewFilters() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                AddNamedSheetViewFilter(package, "Data", "A5:C10"));
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(5, 2);

            Assert.Equal(new[] { "A7:C12" }, NamedSheetViewFilterRefs(document, "Data"));

            sheet.DeleteRows(7, 2);

            Assert.Equal(new[] { "A7:C10" }, NamedSheetViewFilterRefs(document, "Data"));
            Assert.Empty(document.ValidateOpenXml());
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_StructuralRows_RemapsNamedSheetViewFiltersInCompatibilityBranches(bool wrapView) {
            using var seed = ExcelDocument.Create(new MemoryStream());
            seed.AddSheet("Data");
            using var document = SdkPackageSnapshot.EditAndLoad(seed, package => {
                Xnsv.NsvFilter filter = AddNamedSheetViewFilter(package, "Data", "A5:C10");
                var view = (Xnsv.NamedSheetView)filter.Parent!;
                var root = (Xnsv.NamedSheetViews)view.Parent!;
                OpenXmlElement original = wrapView ? view : filter;
                var fallback = (Xnsv.NsvFilter)filter.CloneNode(true);
                fallback.Ref = "D5:F10";
                OpenXmlElement fallbackElement = fallback;
                if (wrapView) {
                    var fallbackView = (Xnsv.NamedSheetView)view.CloneNode(false);
                    fallbackView.Append(fallback);
                    fallbackElement = fallbackView;
                }

                OpenXmlElement owner = original.Parent!;
                original.Remove();
                var choice = new AlternateContentChoice(original) { Requires = "nsv" };
                choice.AddNamespaceDeclaration("nsv", "http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews");
                owner.Append(new AlternateContent(choice, new AlternateContentFallback(fallbackElement)));
                root.Save();
            });
            ExcelSheet sheet = document["Data"];
            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            sheet.InsertRows(5);

            Assert.Equal(new[] { "A6:C11", "D6:F11" }, NamedSheetViewFilterRefs(document, "Data"));
            Assert.Equal(2, Assert.Single(plan.Impacts, impact => impact.Category == "named-sheet-views").ItemCount);

            using var edited = SdkPackageSnapshot.EditAndLoad(document, package => {
                NamedSheetViewsPart part = Assert.Single(GetWorksheetPartByName(package, "Data").NamedSheetViewsParts);
                Xnsv.NsvFilter fallback = part.NamedSheetViews!.Descendants<Xnsv.NsvFilter>()
                    .Single(candidate => candidate.Ancestors<AlternateContentFallback>().Any());
                fallback.Ref = $"D{ExcelA1.MaxRows}:F{ExcelA1.MaxRows}";
                part.NamedSheetViews.Save();
            });
            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => edited["Data"].InsertRows(5));
            Assert.Contains("row limit", exception.Message);
            Assert.Equal("A6:C11", NamedSheetViewFilterRefs(edited, "Data")[0]);
        }

        [Fact]
        public void Test_StructuralRows_PreflightsNamedSheetViewFilters() {
            using var original = ExcelDocument.Create(new MemoryStream());
            original.AddSheet("Data").Cell(1, 1).SetValue("Keep");
            using var document = SdkPackageSnapshot.EditAndLoad(original, package =>
                AddNamedSheetViewFilter(
                    package,
                    "Data",
                    $"A{ExcelA1.MaxRows}:C{ExcelA1.MaxRows}"));
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(1));

            Assert.Contains("row limit", exception.Message);
            Assert.Equal(new[] { $"A{ExcelA1.MaxRows}:C{ExcelA1.MaxRows}" }, NamedSheetViewFilterRefs(document, "Data"));
            Assert.Equal("Keep", sheet.Cell(1, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_RejectsDeletionOfNamedPivotSourceHeader() {
            using var original = ExcelDocument.Create(new MemoryStream());
            CreatePivotSheet(original);
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                PivotCacheDefinition definition = Assert.Single(
                    GetWorksheetPartByName(package, "Data").PivotTableParts).PivotTableCacheDefinitionPart!
                    .PivotCacheDefinition!;
                WorksheetSource source = definition.CacheSource!.WorksheetSource!;
                source.Reference = null;
                source.Sheet = null;
                source.Name = "PivotSource";
                definition.Save();
                Workbook workbook = package.WorkbookPart!.Workbook;
                workbook.DefinedNames = new DefinedNames(
                    new DefinedName("'Data'!$A$1:$B$3") { Name = "PivotSource" });
                workbook.Save();
            });
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(1));

            Assert.Contains("header row", exception.Message);
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                WorksheetSource source = Assert.Single(snapshot.Worksheet("Data").PivotTableParts)
                    .PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheSource!.WorksheetSource!;
                Assert.Equal("PivotSource", source.Name!.Value);
            }
            Assert.Equal("Region", sheet.Cell(1, 1).GetValue<string>());
        }

        private static string[] NamedSheetViewFilterRefs(ExcelDocument document, string sheetName) {
            using var snapshot = SdkPackageSnapshot.Open(document);
            NamedSheetViewsPart part = Assert.Single(snapshot.Worksheet(sheetName).NamedSheetViewsParts);
            return part.NamedSheetViews!.Descendants<Xnsv.NsvFilter>().Select(filter => filter.Ref!.Value!).ToArray();
        }

        private static Xnsv.NsvFilter AddNamedSheetViewFilter(
            SpreadsheetDocument package,
            string sheetName,
            string reference) {
            var filter = new Xnsv.NsvFilter {
                FilterId = "{956D1A31-7677-46F9-BA3B-C56A2CA5EB48}",
                Ref = reference
            };
            var view = new Xnsv.NamedSheetView(filter) {
                Name = "Saved filter",
                Id = "{82030999-1976-4F4D-A705-9218D481B69D}"
            };
            NamedSheetViewsPart part = GetWorksheetPartByName(package, sheetName).AddNewPart<NamedSheetViewsPart>();
            part.NamedSheetViews = new Xnsv.NamedSheetViews(view);
            part.NamedSheetViews.Save();
            return filter;
        }
    }
}
