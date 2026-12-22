using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("Data!#REF!", "#REF!")]
        [InlineData("'It''s here'!#REF!+1", "#REF!")]
        [InlineData("#REF!A1", "#REF!")]
        [InlineData("SUM(#REF!$A$1:$B$5,A1)", "#REF!")]
        [InlineData("SUM(A1:Data!#REF!)", "#REF!")]
        [InlineData("SUM(Data!$A$1:Data!#REF!,A1)", "#REF!")]
        [InlineData("SUM(Data!#REF!:Data!#REF!)", "#REF!")]
        [InlineData("SUM('It''s here'!A1:Data!#REF!,A1)", "#REF!")]
        [InlineData("SUM(T[Cost+Tax]:Data!#REF!)", "#REF!")]
        [InlineData("SUM(INDEX(A1:A2,1):Data!#REF!)", "#REF!")]
        [InlineData("VLOOKUP(A1,Data!#REF!,2,FALSE)", "#REF!")]
        [InlineData("Broken*2", "#REF!")]
        [InlineData("COUNT(Data!#REF!,A1)", "1")]
        [InlineData("IF(A1>1,Data!#REF!,A1+4)", "5")]
        [InlineData("IFERROR(Data!#REF!/#REF!B2,7)", "7")]
        [InlineData("ISERROR('It''s here'!#REF!)", "1")]
        [InlineData("LEN(\"Data!#REF!\")", "10")]
        public void FormulaEvaluator_DeletedReferencesKeepingASheetOrAddressAreErrors(string formula, string expected) {
            using var document = ExcelDocument.Create();
            document.AddSheet("Main");
            ExcelSheet data = document.AddSheet("Data");
            data.Cell(1, 1).Value(3);
            data.Cell(4, 1).Value("Cost+Tax");
            data.Cell(5, 1).Value(1);
            data.AddTable("A4:A5", name: "T");
            document.AddSheet("It's here");
            document.SetNamedRange("Broken", "Data!A1:A2");
            using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package =>
                package.WorkbookPart!.Workbook.DefinedNames!.Elements<DocumentFormat.OpenXml.Spreadsheet.DefinedName>()
                    .Single(name => name.Name == "Broken").Text = "Data!$A$1+Data!#REF!");
            ExcelSheet sheet = edited.Sheets[0];
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(1, 4).Formula(formula);

            Assert.Equal(1, edited.Calculate());

            AssertFormulaCache(sheet, 1, 4, expected);
            Assert.Equal(formula, sheet.GetFormulaText(1, 4));
        }

        [Fact]
        public void FormulaEvaluator_TableColumnNamesWithErrorTextAreNotDeletedReferences() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Main");
            sheet.Cell(1, 1).Value("#REF!A1+1");
            sheet.Cell(1, 2).Value("#REF!+1");
            sheet.Cell(2, 1).Value(3);
            sheet.Cell(2, 2).Value(100);
            sheet.AddTable("A1:B2", name: "T");
            sheet.Cell(4, 1).Formula("SUM(T['#REF!A1+1],T['#REF!A1+1])");

            Assert.Equal(1, document.Calculate());

            AssertFormulaCache(sheet, 4, 1, "6");
        }
    }
}
