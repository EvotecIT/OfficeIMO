using System.Globalization;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    // The expected values were calculated by Microsoft Excel 16.0.20625.
    [Theory]
    // A season of four found in quarterly dates, with a target on a date and between two of them.
    [InlineData("FORECAST.ETS.SEASONALITY(B1:B24,A1:A24)", "4")]
    [InlineData("FORECAST.ETS(46023,B1:B24,A1:A24)", "162.63938737904635")]
    [InlineData("FORECAST.ETS(46113,B1:B24,A1:A24,4)", "145.00014493065879")]
    [InlineData("FORECAST.ETS.CONFINT(46023,B1:B24,A1:A24,0.95,4)", "6.0610285779889477")]
    [InlineData("FORECAST.ETS.STAT(B1:B24,A1:A24,1)", "0.251")]
    [InlineData("FORECAST.ETS.STAT(B1:B24,A1:A24,4)", "0.14175673151653392")]
    [InlineData("FORECAST.ETS.STAT(B1:B24,A1:A24,7)", "2.4525259051999084")]
    // The same values at the ends of months.
    [InlineData("FORECAST.ETS(46082,B1:B24,C1:C24)", "146.13816057249025")]
    [InlineData("FORECAST.ETS.STAT(B1:B24,C1:C24,8)", "31")]
    // Repeated points are averaged or counted, and a season is left out.
    [InlineData("FORECAST.ETS(13,E1:E15,D1:D15,0)", "45.028035481662137")]
    [InlineData("FORECAST.ETS(13,E1:E15,D1:D15,0,1,2)", "0.91535914478553237")]
    [InlineData("FORECAST.ETS(13,E1:E15,D1:D15,0,1,0)", "#NUM!")]
    public void FormulaEvaluator_ExponentialSmoothingMatchesExcel(string formula, string expected) {
        using ExcelDocument workbook = CreateForecastWorkbook(formula);
        workbook.Calculate();
        Assert.True(workbook.Sheets[0].TryGetCachedFormulaValue(1, 7, out string? actual));
        if (double.TryParse(expected, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
            Assert.Equal(number, double.Parse(actual!, CultureInfo.InvariantCulture), Math.Abs(number) * 1e-10);
        else Assert.Equal(expected, actual);
    }

    [Fact]
    public void FormulaEvaluator_ExponentialSmoothingLeavesAnUnclearSeasonToExcel() {
        // Excel finds a season of four here, but the series does not show it clearly enough to be sure of that.
        using ExcelDocument workbook = CreateForecastWorkbook("FORECAST.ETS.SEASONALITY(E1:E15,D1:D15)");
        workbook.Calculate();
        workbook.Sheets[0].TryGetCachedFormulaValue(1, 7, out string? actual);
        Assert.True(string.IsNullOrEmpty(actual));
    }

    private static ExcelDocument CreateForecastWorkbook(string formula) {
        double[] values = { 115.99, 94.78, 88.1, 108.11, 120.97, 106.94, 97.76, 119.07, 127.5, 108.18, 98.32, 134.51, 138.53, 122.24, 112.34,
            137.63, 143.42, 128.93, 123.14, 142.03, 151.64, 137.86, 128.55, 155.54 };
        int[] times = { 1, 2, 2, 3, 4, 5, 6, 6, 6, 7, 8, 9, 10, 11, 12 }, repeated = { 21, 25, 24, 23, 27, 31, 30, 36, 32, 34, 33, 38, 41, 39, 44 };
        ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Forecast");
        for (int index = 0; index < values.Length; index++) {
            sheet.CellValue(index + 1, 1, new DateTime(2020, 1, 1).AddMonths(3 * index).ToOADate());
            sheet.CellValue(index + 1, 2, values[index]);
            sheet.CellValue(index + 1, 3, new DateTime(2024, 2, 1).AddMonths(index).AddDays(-1).ToOADate());
        }
        for (int index = 0; index < times.Length; index++) {
            sheet.CellValue(index + 1, 4, times[index]);
            sheet.CellValue(index + 1, 5, repeated[index]);
        }
        sheet.CellFormula(1, 7, formula);
        return workbook;
    }
}
