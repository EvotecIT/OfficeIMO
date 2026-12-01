using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("style")]
        [InlineData("boolean")]
        [InlineData("order")]
        [InlineData("row")]
        [InlineData("none")]
        public void Column_edit_diagnostics_match_a_full_validation(string defect) {
            using var stream = new MemoryStream();
            using (var created = ExcelDocument.Create(stream)) {
                ExcelSheet source = created.AddSheet("Data");
                for (int row = 1; row <= 40; row++) {
                    source.Cell(row, 1).SetValue(row);
                    source.Cell(row, 2).SetFormula("A" + row + "*2");
                    source.Cell(row, 3).SetValue("Text");
                }
                created.Save(stream);
            }

            stream.Position = 0;
            using var document = ExcelDocument.Load(new MemoryStream(stream.ToArray()));
            ExcelSheet sheet = document.Sheets[0];
            ExcelWorksheetGrid data = sheet.GetOrCreateSheetData();
            ExcelGridRow last = data.Rows.Last();
            ExcelGridCell target = last.Cells()[0];
            switch (defect) {
                case "style": target.StyleIndex = 900U; break;
                case "boolean":
                    target.ValueType = ExcelCellValueType.Boolean;
                    target.ValueText = "7";
                    break;
                case "order":
                    ExcelGridCell formulaCell = last.Cells()[1];
                    ExcelGridMarkup.ClearChildren(formulaCell.Markup);
                    AppendElement(formulaCell, "v", "1");
                    AppendElement(formulaCell, "f", "1+1");
                    break;
                case "row": last.RowIndex = 2_000_000U; break;
            }

            ExcelMutationResult result = sheet.InsertColumnsTransactional(2);
            Assert.Same(data, sheet.GetOrCreateSheetData());

            using var saved = new MemoryStream();
            using (SpreadsheetDocument snapshot = document.OpenXmlDocument.Clone(saved)) {
                using var worksheet = new MemoryStream();
                ExcelSheet.WriteWorksheet(data, worksheet);
                worksheet.Position = 0;
                snapshot.WorkbookPart!.WorksheetParts.Single().FeedData(worksheet);
            }
            saved.Position = 0;
            using var package = SpreadsheetDocument.Open(saved, false);
            string[] expected = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Microsoft365)
                .Validate(package).Select(error => error.Description ?? string.Empty).ToArray();
            Assert.Equal(defect == "none", expected.Length == 0);
            Assert.Equal(expected, result.Diagnostics.Select(item => item.Message).ToArray());

            static void AppendElement(ExcelGridCell cell, string name, string value) {
                var markup = cell.Markup;
                markup.Append(markup.CreateElement(OfficeXmlNamespaces.SpreadsheetML, name)).SetInnerText(value);
            }
        }
    }
}
