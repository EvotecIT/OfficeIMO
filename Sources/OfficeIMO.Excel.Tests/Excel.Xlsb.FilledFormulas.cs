using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelXlsbFilledFormulasTests {
    [Fact]
    public void Formulas_filled_down_an_XLSB_sheet_keep_their_own_references() {
        // The brackets stand for the row. The columns differ in what stays fixed, in names that look like cells, and in
        // references beside the filled ones.
        string[] patterns = {
            "A{0}*2+B{0}", "$A{0}+A$1+$A$1", "SUM($A$1:B{0})", "SUM(A{0}:B$24)", "VLOOKUP(A{0},A:B,2,FALSE)", "SUM(A{0},$1:$3)",
            "LOG10(A{0})", "A{0}&\"A1:B2 \"\"C3\"\"\"", "'Rates'!A{0}*'Q1 sales'!$B{0}", "IF(A{0}>1,INDEX(A:B,A{0},1),\"\")",
            "AA{0}+XFD{0}", "SUM((A{0}:B{0},A$1))"
        };
        using var file = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddSheet("Rates");
            document.AddSheet("Q1 sales");
            foreach (string name in new[] { "A1", "A2", "End" }) document.AddSheet(name);
            // Here A1 and A2 are sheets.
            sheet.Cell(1, 1).Formula("SUM(A1:End!A01)");
            sheet.Cell(2, 1).Formula("SUM(A2:End!A01)");
            for (int row = 1; row <= 24; row++) {
                for (int column = 0; column < patterns.Length; column++) sheet.Cell(row, column + 3).Formula(Fill(patterns[column], row));
            }
            document.Save(file, new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }
        file.Position = 0;

        using ExcelDocument reopened = ExcelDocument.Load(file);
        IReadOnlyDictionary<string, string> formulas = reopened.Sheets[0].BuildResolvedFormulaTextMap();
        Assert.Equal(new[] { "SUM('A1:End'!A1)", "SUM('A2:End'!A1)" }, new[] { formulas["A1"], formulas["A2"] });
        for (int row = 1; row <= 24; row++) {
            for (int column = 0; column < patterns.Length; column++) {
                Assert.Equal(Fill(patterns[column], row), formulas[ExcelA1.CellReference(row, column + 3)]);
            }
        }
    }

    private static string Fill(string pattern, int row) => pattern.Replace("{0}", row.ToString(System.Globalization.CultureInfo.InvariantCulture));
}
