using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_FormulaSearch_ExpandsThreeDimensionalSheetQualifiers() {
            using var document = ExcelDocument.Create(new MemoryStream());
            document.AddSheet("First Sheet");
            document.AddSheet("Middle Sheet");
            document.AddSheet("Last Sheet");
            ExcelSheet summary = document.AddSheet("Summary");
            summary.Cell(1, 1).SetFormula("SUM('First Sheet':'Last Sheet'!B2)");

            ExcelFormulaCellInfo match = Assert.Single(document.SearchFormulas(
                new ExcelFormulaSearchOptions { Reference = "'Middle Sheet'!B2" }));

            Assert.Equal("Summary", match.SheetName);
            Assert.Empty(document.SearchFormulas(
                new ExcelFormulaSearchOptions { Reference = "Summary!B2" }));
        }

        [Fact]
        public void Test_NamedStyleRedefinition_LeavesAmbiguousSharedConsumersUnchanged() {
            using var created = ExcelDocument.Create(new MemoryStream());
            created.AddSheet("First");
            created.AddSheet("Second");
            created["First"].Cell(1, 1).SetValue("Replacement");
            created["First"].Cell(1, 1).SetFillColor(global::OfficeIMO.OfficeColor.Parse("C6EFCE"));
            uint normalFormatId = 0U;
            string normalFormatXml = string.Empty;
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Stylesheet editedStyles = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                CellStyle normal = editedStyles.CellStyles!.Elements<CellStyle>()
                    .Single(style => style.Name?.Value == "Normal");
                normalFormatId = normal.FormatId!.Value;
                normalFormatXml = editedStyles.CellStyleFormats!.Elements<CellFormat>()
                    .ElementAt((int)normalFormatId).OuterXml;
                editedStyles.CellStyles.Append(new CellStyle { Name = "Alias", FormatId = normalFormatId });
                editedStyles.CellStyles.Count = (uint)editedStyles.CellStyles.Count();
            });
            ExcelSheet first = document["First"];
            ExcelSheet second = document["Second"];
            first.ApplyNamedStyle("Alias", "B2:B2");
            second.ApplyNamedStyle("Alias", "C3:C3");
            uint oldAppliedIndex = ExcelWorksheetScan.Cells(first.GetOrCreateSheetData())
                .Single(cell => cell.Reference == "B2").StyleIndex!.Value;

            Assert.Throws<InvalidOperationException>(() => first.DefineNamedStyle("Alias", 1, 1));

            Stylesheet stylesheet = document.SdkWorkbookPart().WorkbookStylesPart!.Stylesheet!;
            foreach (ExcelGridCell applied in new[] {
                ExcelWorksheetScan.Cells(first.GetOrCreateSheetData()).Single(cell => cell.Reference == "B2"),
                ExcelWorksheetScan.Cells(second.GetOrCreateSheetData()).Single(cell => cell.Reference == "C3")
            }) {
                Assert.Equal(oldAppliedIndex, applied.StyleIndex!.Value);
                CellFormat appliedFormat = stylesheet.CellFormats!.Elements<CellFormat>()
                    .ElementAt((int)applied.StyleIndex.Value);
                Assert.Equal(normalFormatId, appliedFormat.FormatId!.Value);
            }
            Assert.Equal(normalFormatId, stylesheet.CellStyles!.Elements<CellStyle>()
                .Single(style => style.Name?.Value == "Normal").FormatId!.Value);
            Assert.Equal(normalFormatXml, stylesheet.CellStyleFormats!.Elements<CellFormat>()
                .ElementAt((int)normalFormatId).OuterXml);
            Assert.Empty(document.ValidateOpenXml());
        }

        [Fact]
        public void Test_TableSchema_PreservesImplicitShownTotalsRow() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet createdSheet = created.AddSheet("Data");
            createdSheet.Cell(1, 1).SetValue("A");
            createdSheet.Cell(1, 2).SetValue("B");
            createdSheet.Cell(2, 1).SetValue(1);
            createdSheet.Cell(2, 2).SetValue(2);
            createdSheet.Cell(3, 1).SetValue("Total");
            createdSheet.AddTable("A1:B3", true, "DataTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Table editedTable = package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts.Single().Table!;
                editedTable.TotalsRowShown = true;
                editedTable.TotalsRowCount = null;
            });
            ExcelSheet sheet = document["Data"];

            Assert.Throws<InvalidOperationException>(() =>
                sheet.SetTableSchema("DataTable", new[] { "A", "B" }, "A1:B1"));

            sheet.SetTableSchema("DataTable", new[] { "A", "B" }, "A1:B2");

            // Read the engine's table markup: a saved copy would run the save-time AutoFilter cleanup first.
            OfficeIMO.OpenXml.Internal.OfficeXmlNode table = Assert.Single(OfficeIMO.Excel.OpenXml.ExcelPartRef.Worksheet(sheet)
                .PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.Table)).Root;
            Assert.Equal("A1:B2", table.Attribute("ref"));
            Assert.Equal("A1:B1", table.Child(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "autoFilter").Attribute("ref"));
            Assert.Empty(document.ValidateOpenXml());
        }
    }
}
