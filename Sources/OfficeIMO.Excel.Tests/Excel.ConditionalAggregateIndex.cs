using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelConditionalAggregateIndexTests {
    private const int LastRow = 64;

    /// <summary>
    /// Formulas that search a column another formula has searched find its rows by value. They give the same result as
    /// the only formula of a workbook, which reads the column through.
    /// </summary>
    [Fact]
    public void RepeatedSearchesOfAColumnMatchASingleSearch() {
        string[] criteria = {
            "\"North\"", "\"north\"", "\"=NORTH\"", "5", "\"5\"", "\"=5\"", "5.0", "0", "0.1+0.2", "\"\"", "\"=\"", "TRUE", "\"TRUE\"", "\"#N/A\"", "#N/A",
            "\"missing\"", "\"<>North\"", "\">4\"", "\"N*\"", "\"~*\"", "A2", "A7", "A64"
        };
        var formulas = new List<string>();
        foreach (string criterion in criteria) {
            formulas.Add($"COUNTIF(A1:A{LastRow},{criterion})");
            formulas.Add($"COUNTIF(A:A,{criterion})");
            formulas.Add($"SUMIF(A1:A{LastRow},{criterion},B1:B{LastRow})");
            formulas.Add($"SUMIFS(B1:B{LastRow},A1:A{LastRow},{criterion},C1:C{LastRow},\"odd\")");
            formulas.Add($"SUMIFS(B:B,A:A,{criterion},C:C,\"odd\")");
            formulas.Add($"MAXIFS(B1:B{LastRow},C1:C{LastRow},\"even\",A1:A{LastRow},{criterion})");
            formulas.Add($"IFERROR(AVERAGEIFS(B1:B{LastRow},A1:A{LastRow},{criterion}),-1)");
        }

        object?[] together = Calculate(formulas);

        for (int index = 0; index < formulas.Count; index++) {
            Assert.True(Equals(Calculate(new[] { formulas[index] })[0], together[index]), $"{formulas[index]} gave {together[index]}");
        }
        Assert.Equal(16d, together[0]);
    }

    private static object?[] Calculate(IReadOnlyList<string> formulas) {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= LastRow; row++) {
            switch (row % 8) {
                case 0: sheet.Cell(row, 1).SetValue("North"); break;
                case 1: sheet.Cell(row, 1).SetValue("NORTH"); break;
                case 2: sheet.Cell(row, 1).SetValue(5d); break;
                case 3: sheet.Cell(row, 1).SetValue("5"); break;
                case 4: sheet.Cell(row, 1).SetValue(row % 16 == 4); break;
                case 5: sheet.Cell(row, 1).Formula("NA()"); break;
                case 6: sheet.Cell(row, 1).Formula("0.1+0.2"); break;
            }
            sheet.Cell(row, 2).SetValue(row * 0.1);
            sheet.Cell(row, 3).SetValue(row % 3 == 0 ? "odd" : "even");
        }
        for (int index = 0; index < formulas.Count; index++) sheet.Cell(index + 1, 5).Formula(formulas[index]);
        document.Calculate();
        return Enumerable.Range(1, formulas.Count).Select(row => sheet.Cell(row, 5).GetValue<object>()).ToArray();
    }
}
