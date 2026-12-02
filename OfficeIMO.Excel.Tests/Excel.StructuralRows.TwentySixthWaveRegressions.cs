using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesPendingFormulaFromAnotherSheet() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).SetFormula("Data!A5");
            Assert.True(document.HasPendingDirectCellValues);
            ExcelSheet data = AddWorksheetWithoutMaterializingPending(document, "Data");

            ExcelRowMutationPlan plan = data.PlanInsertRows(5);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(1, formulas.ItemCount);
            Assert.True(document.HasPendingDirectCellValues);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanPreflightsPendingFormulaFromAnotherSheet() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet summary = document.AddSheet("Summary");
            for (int column = 1; column <= 128; column++) {
                summary.Cell(1, column).SetValue(column);
            }
            summary.Cell(1, 129).SetFormula($"Data!A{ExcelA1.MaxRows}");
            Assert.True(document.HasPendingDirectCellValues);
            ExcelSheet data = AddWorksheetWithoutMaterializingPending(document, "Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => data.PlanInsertRows(1));

            Assert.Contains("row limit", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.True(document.HasPendingDirectCellValues);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesNamedSheetViewFilters() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            SetRawNamedSheetViewFilter(sheet, "A5:C10");

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            ExcelMutationImpact views = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "named-sheet-views");
            Assert.Equal(1, views.ItemCount);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesCrossSheetDataConsolidation() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("Data");
            created.AddSheet("Summary");

            using (var planned = LoadState("B5:B6")) {
                ExcelRowMutationPlan plan = planned["Data"].PlanInsertRows(5);

                ExcelMutationImpact consolidation = Assert.Single(
                    plan.Impacts,
                    impact => impact.Category == "data-consolidation");
                Assert.Equal(1, consolidation.ItemCount);
            }

            string lastRow = $"B{ExcelA1.MaxRows}";
            using var document = LoadState(lastRow);
            document["Data"].InsertRows(5);

            Worksheet saved = document["Summary"].SdkWorksheetPart().Worksheet;
            Assert.Equal("A6:A7", saved.GetFirstChild<DataConsolidate>()!.Descendants<DataReference>().Single().Reference!.Value);
            Assert.Equal(lastRow, saved.GetFirstChild<WorksheetExtensionList>()!.Descendants()
                .Single(element => element.LocalName == "dataRef").GetAttribute("ref", string.Empty).Value);

            ExcelDocument LoadState(string vendorRange) => SdkPackageSnapshot.EditAndLoad(created, package => {
                WorkbookPart workbookPart = package.WorkbookPart!;
                Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == "Summary");
                Worksheet worksheet = ((WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!)).Worksheet;
                worksheet.Append(new DataConsolidate(new DataReferences(new DataReference { Sheet = "Data", Reference = "A5:A6" })) {
                    Function = DataConsolidateFunctionValues.Sum
                });
                var vendor = new OpenXmlUnknownElement("v", "metadata", "urn:officeimo:consolidation-test");
                vendor.Append(new DataReference { Sheet = "Data", Reference = vendorRange });
                worksheet.Append(new WorksheetExtensionList(new WorksheetExtension(vendor) { Uri = "urn:officeimo:consolidation-test" }));
            });
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanUsesAnchoredTableFormulaSemantics() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet createdSheet = created.AddSheet("Data");
            createdSheet.Cell(1, 1).SetValue("Value");
            createdSheet.Cell(1, 2).SetValue("Result");
            createdSheet.Cell(2, 1).SetValue(10);
            createdSheet.Cell(3, 1).SetValue(20);
            createdSheet.AddTable(
                "A1:B3",
                hasHeader: true,
                name: "CalculatedData",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Table table = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts).Table;
                TableColumn resultColumn = table.Descendants<TableColumn>()
                    .Single(column => column.Name?.Value == "Result");
                resultColumn.Append(new CalculatedColumnFormula("A3+SUM(A3:A4)+$A$3"), new TotalsRowFormula("$A$3"));
            });
            ExcelSheet sheet = document["Data"];

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(2);

            ExcelMutationImpact formulas = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "formula-references");
            Assert.Equal(2, formulas.ItemCount);
            TableColumn savedColumn = Assert.Single(sheet.SdkWorksheetPart().TableDefinitionParts).Table.Descendants<TableColumn>()
                .Single(column => column.Name?.Value == "Result");
            Assert.Equal("A3+SUM(A3:A4)+$A$3", savedColumn.CalculatedColumnFormula!.Text);
            Assert.Equal("$A$3", savedColumn.TotalsRowFormula!.Text);
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanPrefersTargetSemanticsForSharedCharts() {
            using var created = ExcelDocument.Create(new MemoryStream());
            AddChartOwnerSheet(created, "First owner");
            AddChartOwnerSheet(created, "Data");
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                WorkbookPart workbookPart = package.WorkbookPart!;
                DrawingsPart DrawingsOf(string name) {
                    Sheet entry = workbookPart.Workbook.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name?.Value == name);
                    return ((WorksheetPart)workbookPart.GetPartById(entry.Id!.Value!)).DrawingsPart!;
                }

                ChartPart sharedChartPart = Assert.Single(DrawingsOf("First owner").ChartParts);
                sharedChartPart.ChartSpace.Descendants<C.Formula>().First().Text = "A5";
                DrawingsPart dataDrawings = DrawingsOf("Data");
                ChartPart replacedPart = Assert.Single(dataDrawings.ChartParts);
                string relationshipId = dataDrawings.GetIdOfPart(replacedPart);
                dataDrawings.DeletePart(replacedPart);
                dataDrawings.AddPart(sharedChartPart, relationshipId);
            });
            ExcelSheet data = document["Data"];

            ExcelRowMutationPlan plan = data.PlanInsertRows(5);

            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "formula-references" && impact.ItemCount == 1);
            Assert.Contains(plan.Impacts, impact =>
                impact.Category == "drawings" && impact.ItemCount > 0);
        }

        private static void AddChartOwnerSheet(ExcelDocument document, string name) {
            ExcelSheet sheet = document.AddSheet(name);
            sheet.Cell(1, 1).SetValue("Category");
            sheet.Cell(1, 2).SetValue("Value");
            sheet.Cell(2, 1).SetValue("One");
            sheet.Cell(2, 2).SetValue(1);
            sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
        }

        [Fact]
        public void Test_StructuralRows_MutationPlanIncludesEmptyRowRecords() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.GetOrCreateSheetData().Append(new ExcelGridRow { RowIndex = 5U, Height = 24D, CustomHeight = true });

            ExcelRowMutationPlan plan = sheet.PlanInsertRows(5);

            ExcelMutationImpact rows = Assert.Single(
                plan.Impacts,
                impact => impact.Category == "worksheet-rows");
            Assert.Equal(1, rows.ItemCount);
            Assert.DoesNotContain(plan.Impacts, impact => impact.Category == "worksheet-cells");
        }

        /// <summary>Adds a worksheet through the workbook's own parts so pending cell values stay pending.</summary>
        private static ExcelSheet AddWorksheetWithoutMaterializingPending(
            ExcelDocument document,
            string name) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbookPart = document.WorkbookPartRoot;
            ExcelPartRef worksheetPart = workbookPart.AddNewPart(ExcelPartKind.Worksheet);
            worksheetPart.Feed(Encoding.UTF8.GetBytes(new Worksheet(new SheetData()).OuterXml));
            OfficeXmlNode sheets = document.WorkbookRoot.Child(ns, "sheets");
            uint sheetId = 0U;
            foreach (OfficeXmlNode existing in sheets.Children(ns, "sheet")) {
                sheetId = Math.Max(sheetId, existing.UInt32Attribute("sheetId") ?? 0U);
            }
            OfficeXmlNode sheetElement = AppendRawMarkup(sheets, new Sheet {
                Id = workbookPart.GetIdOfPart(worksheetPart),
                SheetId = sheetId + 1U,
                Name = name
            });
            return new ExcelSheet(document, workbookPart, sheetElement);
        }
    }
}
