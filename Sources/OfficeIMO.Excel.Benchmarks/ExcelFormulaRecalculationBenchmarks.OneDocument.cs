#if NET10_0_OR_GREATER
using BenchmarkDotNet.Attributes;
using RecursiveAI.OneDocument.Spreadsheets;

namespace OfficeIMO.Excel.Benchmarks;

public partial class ExcelFormulaRecalculationBenchmarks {
    private Workbook? _oneDocument;

    private void SetupOneDocument(byte[] workbook, string detail, Observation expected, int lastRow) {
        _oneDocument = Workbook.Open(new MemoryStream(workbook));
        ExcelOutputValidation.Check("OneDocument.Spreadsheets", "Default", detail, () => {
            int calculated = OneDocument();
            int formulas = Rows * FormulasPerRow + 4;
            if (calculated != formulas) throw new InvalidDataException($"OneDocument calculated {calculated} of {formulas} formulas.");
            Worksheet sheet = _oneDocument.Sheets["Orders"];
            expected.Check(new Observation(
                sheet[lastRow + 2, 5].Number,
                sheet[lastRow + 2, 6].Number,
                sheet[lastRow + 2, 7].Number,
                sheet[lastRow + 2, 8].Number,
                SumColumn(row => sheet[row, 8].Number, lastRow),
                ConditionalTotals ? SumColumn(row => sheet[row, 10].Number, lastRow) : 0,
                sheet[2, 11].Text));
        });
    }

    /// <summary>
    /// Calculates every formula through RecalculateAll, not the incremental Recalculate, with the default options.
    /// Those use several threads for large sets of formulas.
    /// </summary>
    [Benchmark]
    [BenchmarkCategory("library:OneDocument.Spreadsheets", "case:Default")]
    public int OneDocument() => _oneDocument!.RecalculateAll().Evaluated;
}
#endif
