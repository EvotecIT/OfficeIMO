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
    // A target between two past points, a season far longer than the series and a target before the first point.
    [InlineData("FORECAST.ETS(23.5,J1:J24,F1:F24,4)", "149.96474290025913")]
    [InlineData("FORECAST.ETS(25,J1:J24,F1:F24,8761)", "146.54306475160135")]
    [InlineData("FORECAST.ETS(0,B1:B24,A1:A24,4)", "#NUM!")]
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

    [Fact]
    public void FormulaEvaluator_ExponentialSmoothingRefusesATimelineWithoutAnEnd() {
        using ExcelDocument workbook = CreateForecastWorkbook("FORECAST.ETS(1,I1:I5,H1:H5,0)");
        double[] times = { 0, 0.001, 0.002, 0.003, 1E308 };
        for (int index = 0; index < times.Length; index++) {
            workbook.Sheets[0].CellValue(index + 1, 8, times[index]);
            workbook.Sheets[0].CellValue(index + 1, 9, index);
        }
        workbook.Calculate();
        Assert.True(workbook.Sheets[0].TryGetCachedFormulaValue(1, 7, out string? actual));
        Assert.Equal("#NUM!", actual);
    }

    [Theory]
    [InlineData("FORECAST.ETS(3,I1:I2,H1:H2,0)", 3e155)]
    [InlineData("FORECAST.ETS.STAT(I1:I2,H1:H2,1,0)", 0.9)]
    [InlineData("FORECAST.ETS.STAT(I1:I2,H1:H2,2,0)", 0.001)]
    public void FormulaEvaluator_ExponentialSmoothingFitsVeryLargeValues(string formula, double expected) {
        using ExcelDocument workbook = CreateForecastWorkbook(formula);
        for (int index = 1; index <= 2; index++) {
            workbook.Sheets[0].CellValue(index, 8, index);
            workbook.Sheets[0].CellValue(index, 9, index * 1e155);
        }
        workbook.Calculate();
        Assert.True(workbook.Sheets[0].TryGetCachedFormulaValue(1, 7, out string? actual));
        Assert.Equal(expected, double.Parse(actual!, CultureInfo.InvariantCulture), expected * 1e-10);
    }

    private static ExcelDocument CreateForecastWorkbook(string formula) {
        double[] values = { 115.99, 94.78, 88.1, 108.11, 120.97, 106.94, 97.76, 119.07, 127.5, 108.18, 98.32, 134.51, 138.53, 122.24, 112.34,
            137.63, 143.42, 128.93, 123.14, 142.03, 151.64, 137.86, 128.55, 155.54 };
        double[] numbered = { 110.9135, 96.9492, 84.9833, 113.3723, 118.5014, 105.3254, 92.7356, 126.4369, 129.0248, 112.9494, 102.0525, 129.368,
            140.8699, 120.8585, 114.6697, 136.3963, 141.3092, 128.6643, 120.5843, 144.7018, 155.2522, 133.3025, 126.8053, 153.1635 };
        int[] times = { 1, 2, 2, 3, 4, 5, 6, 6, 6, 7, 8, 9, 10, 11, 12 }, repeated = { 21, 25, 24, 23, 27, 31, 30, 36, 32, 34, 33, 38, 41, 39, 44 };
        ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Forecast");
        for (int index = 0; index < values.Length; index++) {
            sheet.CellValue(index + 1, 1, new DateTime(2020, 1, 1).AddMonths(3 * index).ToOADate());
            sheet.CellValue(index + 1, 2, values[index]);
            sheet.CellValue(index + 1, 3, new DateTime(2024, 2, 1).AddMonths(index).AddDays(-1).ToOADate());
            sheet.CellValue(index + 1, 6, index + 1);
            sheet.CellValue(index + 1, 10, numbered[index]);
        }
        for (int index = 0; index < times.Length; index++) {
            sheet.CellValue(index + 1, 4, times[index]);
            sheet.CellValue(index + 1, 5, repeated[index]);
        }
        sheet.CellFormula(1, 7, formula);
        return workbook;
    }
}
